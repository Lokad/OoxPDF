using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static class DocxSectionNavigationTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public static void DocxVerticalBodySectionReportsItsOwnTextDirection()
    {
        foreach (var mode in Modes)
        {
            foreach (var directions in new[] { ("lrTb", "lrTb"), ("tbRl", "lrTb"), ("lrTb", "tbLrV") })
            {
                XElement Section(string direction) => new(W + "sectPr",
                    new XElement(W + "textDirection", new XAttribute(W + "val", direction)));
                var terminal = Section(directions.Item2);
                terminal.Add(new XElement(W + "sectPrChange", new XAttribute(W + "id", 1), Section("tbRl")));
                var paragraph = new XElement(W + "p",
                    new XElement(W + "pPr", Section(directions.Item1)),
                    new XElement(W + "r", new XElement(W + "t", "Body text stays in order")));
                var body = new XElement(W + "body",
                    new XElement(W + "sdt", new XElement(W + "sdtContent", paragraph)), terminal);
                using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/document.xml"] = new XElement(W + "document", body).ToString(SaveOptions.DisableFormatting),
                });
                var diagnostics = new List<OoxPdfDiagnostic>();
                var document = new DocxReader().Read(OoxPackage.Open(input, default), diagnostics.Add, default, mode);
                TestAssert.Equal("Body text stays in order", string.Concat(document.Paragraphs.Single().Runs.Select(run => run.Text)));
                TestAssert.Equal(0, document.Tables.Count);
                TestAssert.Equal(0, diagnostics.Count(d => d.Id == "DOCX_TABLE_TEXT_DIRECTION"));
                var sectionWarnings = diagnostics.Where(d => d.Id == "DOCX_SECTION_TEXT_DIRECTION").ToArray();
                TestAssert.Equal(directions == ("lrTb", "lrTb") ? 0 : 1, sectionWarnings.Length);
                if (sectionWarnings.SingleOrDefault() is { } warning)
                {
                    TestAssert.Equal("/word/document.xml", warning.PartName);
                    TestAssert.Equal("Horizontal body flow", warning.Fallback);
                }
            }
        }
    }

    public static void DocxContinuousTerminalColumnsKeepTheirPhysicalPageBand()
    {
        foreach (var mode in Modes)
        {
            DocxLayout shared = Layout(mode, height: 8000);
            DocxLayoutPage page = shared.Pages.Single();
            var band = page.ContinuousColumnBands.Single();
            TestAssert.Equal(1, page.ColumnFrames.Count);
            TestAssert.Equal(2, band.Columns.Count);
            TestAssert.Equal("oddPage", page.SectionProperties.BreakTypeValue);
            TestAssert.Equal(1, page.GetPageNumber(1).Displayed);
            var (owner, left, right) = (Find(page, "Ending line"), Find(page, "Left line"), Find(page, "Right line"));
            TestAssert.Equal(left.BaselineY, right.BaselineY);
            TestAssert.Equal(12d, owner.BaselineY - left.BaselineY);
            TestAssert.Equal(band.Columns[0].X, left.X);
            TestAssert.Equal(band.Columns[1].X, right.X);

            var spaced = Layout(mode, height: 8000, after: 960).Pages.Single();
            var spacedBand = spaced.ContinuousColumnBands.Single();
            var (spacedLeft, spacedRight) = (Find(spaced, "Left line"), Find(spaced, "Right line"));
            TestAssert.Equal(band.Top - 48d, spacedBand.Top);
            TestAssert.Equal(owner.BaselineY, Find(spaced, "Ending line").BaselineY);
            TestAssert.Equal(left.BaselineY - 48d, spacedLeft.BaselineY);
            TestAssert.Equal(right.BaselineY - 48d, spacedRight.BaselineY);
            TestAssert.Equal(left.X, spacedLeft.X);
            TestAssert.Equal(right.X, spacedRight.X);

            // Three 12pt outgoing lines leave only 5pt on this sheet.
            // Neither empty column may consume a new 12pt line below the margin.
            DocxLayout shallow = Layout(mode, height: 1300);
            TestAssert.Equal(2, shallow.Pages.Count);
            TestAssert.Equal(0, shallow.Pages[0].ContinuousColumnBands.Count);
            TestAssert.True(!shallow.Pages[0].Items.OfType<DocxTextLineLayout>().Any(line =>
                line.Text.Contains("Left line", StringComparison.Ordinal) || line.Text.Contains("Right line", StringComparison.Ordinal)),
                "The empty shallow band advances to a full-height physical page.");
            var fresh = shallow.Pages[1];
            TestAssert.Equal(0, fresh.ContinuousColumnBands.Count);
            TestAssert.Equal(Find(fresh, "Left line").BaselineY, Find(fresh, "Right line").BaselineY);

            DocxLayout parity = Layout(mode, height: 8000, incomingType: "oddPage");
            TestAssert.Equal(3, parity.Pages.Count);
            TestAssert.True(parity.Pages[1].IsBlankParityPage, "A real incoming odd-page break retains the physical filler.");
            Find(parity.Pages[2], "Right line");
            DocxLayout formatted = Layout(mode, height: 8000, format: "upperRoman");
            TestAssert.Equal(2, formatted.Pages.Count);
            TestAssert.Equal(0, formatted.Pages[0].ContinuousColumnBands.Count);
            Find(formatted.Pages[1], "Left line");

            DocxLayout automatic = Layout(mode, height: 8000, columnCount: 3);
            TestAssert.Equal(2, automatic.Pages.Count);
            TestAssert.Equal(0, automatic.Pages[0].ContinuousColumnBands.Count);
            Find(automatic.Pages[1], "Right line");
        }

        static DocxTextLineLayout Find(DocxLayoutPage page, string text) => page.Items.OfType<DocxTextLineLayout>()
            .Single(line => line.Text.TrimEnd() == text);

        static DocxLayout Layout(OoxPdfDocxMarkupMode mode, int height, string incomingType = "continuous",
            string? format = null, int columnCount = 2, int after = 0)
        {
            XElement Section(string type, bool columns = false) => new(W + "sectPr",
                new XElement(W + "type", new XAttribute(W + "val", type)),
                new XElement(W + "pgSz", new XAttribute(W + "w", 12240), new XAttribute(W + "h", height)),
                new XElement(W + "pgMar", new XAttribute(W + "top", 240), new XAttribute(W + "bottom", 240),
                    new XAttribute(W + "left", 720), new XAttribute(W + "right", 720)),
                columns && format is not null ? new XElement(W + "pgNumType", new XAttribute(W + "fmt", format)) : null,
                columns ? new XElement(W + "cols", new XAttribute(W + "num", columnCount), new XAttribute(W + "space", 360)) : null);

            XElement Line(string text, XElement? section = null, bool breakBefore = false) => new(W + "p",
                new XElement(W + "pPr", new XElement(W + "spacing", new XAttribute(W + "before", 0), new XAttribute(W + "after", section is null ? 0 : after),
                    new XAttribute(W + "line", 240), new XAttribute(W + "lineRule", "exact")), section),
                new XElement(W + "r", breakBefore ? new XElement(W + "br", new XAttribute(W + "type", "column")) : null,
                    new XElement(W + "t", text)));

            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/document.xml"] = new XElement(W + "document", new XElement(W + "body",
                    Line("First line"), Line("Second line"), Line("Ending line", Section("oddPage")),
                    Line("Left line"), Line("Right line", breakBefore: true), Section(incomingType, columns: true)))
                    .ToString(SaveOptions.DisableFormatting),
            });
            return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(DocxTests.ReadDocx(input, mode), new DocxTests.FamilyWidthTextMeasurer(), default);
        }
    }

    public static void DocxSequentialColumnsRetainSpaceBeforeOnlyInMidSheetBand()
    {
        foreach (var mode in Modes)
        {
            foreach (var (rightText, keepNext, firstPainted, startGap) in new[]
            {
                ("Right heading", true, "Right heading", 12d),
                ("", false, "Right successor", 24d),
                ("Right prose", false, "Right prose", 12d)
            })
            {
                using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/document.xml"] = new XElement(W + "document", new XElement(W + "body",
                        Lines(["Opening 1", "Opening 2", "Opening 3"], after: 240, section: Section("nextPage", columns: false)),
                        Lines(["Left heading"], before: 240),
                        Lines(Enumerable.Range(1, 9).Select(index => $"Left fill {index}").ToArray()),
                        Lines([rightText], before: 240, keepNext: keepNext),
                        Lines(["Right successor"], section: Section("continuous", columns: true)),
                        Lines(Enumerable.Range(1, 14).Select(index => $"Page-top left {index}").ToArray()),
                        Lines(["Page-top right"], before: 240),
                        Section("nextPage", columns: true))).ToString(SaveOptions.DisableFormatting),
                });
                var layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                    .Create(DocxTests.ReadDocx(input, mode), new DocxTests.FamilyWidthTextMeasurer(), default);

                TestAssert.Equal(2, layout.Pages.Count);
                var shared = layout.Pages[0];
                var band = shared.ContinuousColumnBands.Single();
                var left = Find(shared, "Left heading");
                var right = Find(shared, firstPainted);
                TestAssert.Equal(band.Columns[0].X, left.X);
                TestAssert.Equal(band.Columns[0].X, Find(shared, "Left fill 9").X);
                TestAssert.Equal(band.Columns[1].X, right.X);
                TestAssert.Equal(band.Columns[1].X, Find(shared, "Right successor").X);
                TestAssert.Equal(24d, Find(shared, "Opening 3").BaselineY - left.BaselineY);
                TestAssert.Equal(startGap, left.BaselineY - right.BaselineY);

                var pageTop = layout.Pages[1];
                TestAssert.Equal(0, pageTop.ContinuousColumnBands.Count);
                var fullHeightLeft = Find(pageTop, "Page-top left 1");
                var fullHeightRight = Find(pageTop, "Page-top right");
                TestAssert.Equal(pageTop.ColumnFrames[0].X, fullHeightLeft.X);
                TestAssert.Equal(pageTop.ColumnFrames[1].X, fullHeightRight.X);
                TestAssert.Equal(fullHeightLeft.BaselineY, fullHeightRight.BaselineY);
            }

            var terminalText = Enumerable.Range(1, 25).Select(index => $"Terminal line {index:00}").ToArray();
            foreach (bool bareCarrier in new[] { true, false })
            {
                var carrier = new XElement(W + "p", new XElement(W + "pPr",
                    bareCarrier ? null : new XElement(W + "spacing", new XAttribute(W + "line", 240),
                        new XAttribute(W + "lineRule", "exact")),
                    Section("nextPage", columns: false)));
                using var terminal = TestFixtures.CreateZipPackage(new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>",
                        """<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>""",
                        StringComparison.Ordinal),
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/_rels/document.xml.rels"] = """
                        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                          <Relationship Id="Styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                        </Relationships>
                        """,
                    ["word/styles.xml"] = $"""
                        <w:styles xmlns:w="{W}"><w:docDefaults><w:pPrDefault><w:pPr>
                          <w:spacing w:line="240" w:lineRule="exact"/>
                        </w:pPr></w:pPrDefault></w:docDefaults></w:styles>
                        """,
                    ["word/document.xml"] = new XElement(W + "document", new XElement(W + "body",
                        Lines(["Opening 1", "Opening 2", "Opening 3"]), carrier,
                        terminalText.Select(text => Lines([text])),
                        Section("continuous", columns: true))).ToString(SaveOptions.DisableFormatting),
                });
                var terminalLayout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                    .Create(DocxTests.ReadDocx(terminal, mode), new DocxTests.FamilyWidthTextMeasurer(), default);

                TestAssert.Equal(2, terminalLayout.Pages.Count);
                var firstSheet = terminalLayout.Pages[0];
                var terminalBand = firstSheet.ContinuousColumnBands.Single();
                var firstTerminalLine = Find(firstSheet, terminalText[0]);
                TestAssert.Equal(bareCarrier ? 12d : 24d, Find(firstSheet, "Opening 3").BaselineY - firstTerminalLine.BaselineY);
                TestAssert.Equal(terminalBand.Columns[0].X, firstTerminalLine.X);
                TestAssert.True(firstSheet.Items.OfType<DocxTextLineLayout>().Any(line =>
                    line.X == terminalBand.Columns[1].X && line.Text.StartsWith("Terminal line ", StringComparison.Ordinal)),
                    "The terminal text continues in the second live column before opening another sheet.");
                var nextSheet = terminalLayout.Pages[1];
                TestAssert.Equal(0, nextSheet.ContinuousColumnBands.Count);
                TestAssert.Equal(nextSheet.ColumnFrames[0].X, Find(nextSheet, terminalText[^1]).X);
                var placedTerminalText = terminalLayout.Pages.SelectMany(sheet => sheet.Items)
                    .OfType<DocxTextLineLayout>().Select(line => line.Text.TrimEnd())
                    .Where(text => text.StartsWith("Terminal line ", StringComparison.Ordinal));
                TestAssert.True(terminalText.SequenceEqual(placedTerminalText),
                    "Each terminal line is present exactly once and stays in source order.");
            }
        }

        static DocxTextLineLayout Find(DocxLayoutPage page, string text) =>
            page.Items.OfType<DocxTextLineLayout>().Single(line => line.Text.TrimEnd() == text);

        static XElement Section(string type, bool columns) => new(W + "sectPr",
            new XElement(W + "type", new XAttribute(W + "val", type)),
            new XElement(W + "pgSz", new XAttribute(W + "w", 12240), new XAttribute(W + "h", 4000)),
            new XElement(W + "pgMar", new XAttribute(W + "top", 240), new XAttribute(W + "bottom", 240),
                new XAttribute(W + "left", 720), new XAttribute(W + "right", 720)),
            columns ? new XElement(W + "cols", new XAttribute(W + "num", 2), new XAttribute(W + "space", 360)) : null);

        static XElement Lines(string[] text, int before = 0, int after = 0, bool keepNext = false, XElement? section = null) =>
            new(W + "p",
                new XElement(W + "pPr", keepNext ? new XElement(W + "keepNext") : null,
                    new XElement(W + "spacing", new XAttribute(W + "before", before), new XAttribute(W + "after", after),
                        new XAttribute(W + "line", 240), new XAttribute(W + "lineRule", "exact")), section),
                new XElement(W + "r", text.SelectMany((line, index) => index == 0
                    ? new[] { new XElement(W + "t", line) }
                    : new[] { new XElement(W + "br"), new XElement(W + "t", line) })));
    }

    public static void DocxBalancedContinuousColumnsResumeAfterBothOwners()
    {
        foreach (var mode in Modes)
        {
            var balanced = Layout(mode, 8000);
            DocxLayoutPage page = balanced.Pages.Single();
            var band = page.ContinuousColumnBands.Single();
            TestAssert.Equal(1, page.ColumnFrames.Count);
            var lines = page.Items.OfType<DocxTextLineLayout>().ToDictionary(line => line.Text.TrimEnd());
            double left = page.ColumnFrames[0].X;
            double right = band.Columns[1].X;
            TestAssert.Equal(left, lines["Earlier"].X);
            TestAssert.Equal(left, lines["Left one"].X);
            TestAssert.Equal(left, lines["Left two"].X);
            TestAssert.Equal(right, lines["Right one"].X);
            TestAssert.Equal(right, lines["Right two"].X);
            TestAssert.Equal(right, lines["Right three"].X);
            TestAssert.Equal(left, lines["Later"].X);
            TestAssert.Equal(48d, lines["Earlier"].BaselineY - lines["Left one"].BaselineY);
            TestAssert.Equal(12d, lines["Right one"].BaselineY - lines["Left one"].BaselineY);
            TestAssert.Equal(lines["Left two"].BaselineY, lines["Right three"].BaselineY);
            TestAssert.Equal(24d, lines["Left two"].BaselineY - lines["Later"].BaselineY);
            TestAssert.True(band.Contains(lines["Right three"].SourceBlockIndex), "The last column line keeps its source band.");
            TestAssert.True(!band.Contains(lines["Later"].SourceBlockIndex), "The resumed body is outside the column band's source range.");
            var pageSnapshot = DocxLayoutSnapshot.FromLayout(balanced).Pages.Single();
            TestAssert.Equal(1, pageSnapshot.Items.Single(item => item.SourceBlockIndex == lines["Right three"].SourceBlockIndex).ColumnIndex);
            TestAssert.Equal(0, pageSnapshot.Items.Single(item => item.SourceBlockIndex == lines["Later"].SourceBlockIndex).ColumnIndex);

            var trailingSpace = Layout(mode, 8000, closingAfter: 120).Pages.Single().Items
                .OfType<DocxTextLineLayout>().ToDictionary(line => line.Text.TrimEnd());
            TestAssert.Equal(right, trailingSpace["Right three"].X);
            TestAssert.Equal(30d, trailingSpace["Right three"].BaselineY - trailingSpace["Later"].BaselineY);

            var deeperLeft = Layout(mode, 8000, openingBefore: 360).Pages.Single().Items
                .OfType<DocxTextLineLayout>().ToDictionary(line => line.Text.TrimEnd());
            TestAssert.Equal(6d, deeperLeft["Right three"].BaselineY - deeperLeft["Left two"].BaselineY);
            TestAssert.Equal(24d, deeperLeft["Left two"].BaselineY - deeperLeft["Later"].BaselineY);

            DocxLayoutPage explicitPage = Layout(mode, 8000, leadingBreakRuns: [ColumnBreakRun()]).Pages.Single();
            var explicitBand = explicitPage.ContinuousColumnBands.Single();
            var explicitLines = explicitPage.Items.OfType<DocxTextLineLayout>().ToDictionary(line => line.Text.TrimEnd());
            TestAssert.Equal(left, explicitLines["Right one"].X);
            TestAssert.Equal(right, explicitLines["Right two"].X);
            TestAssert.Equal(right, explicitLines["Right three"].X);
            TestAssert.Equal(left, explicitLines["Later"].X);
            TestAssert.Equal(12d, explicitLines["Right two"].BaselineY - explicitLines["Left one"].BaselineY);
            TestAssert.Equal(36d, explicitLines["Right one"].BaselineY - explicitLines["Later"].BaselineY);
            TestAssert.True(!explicitBand.Contains(explicitLines["Later"].SourceBlockIndex), "The full-width continuation follows the authored band.");

            foreach (XElement[] breakRuns in new XElement[][]
            {
                [ColumnBreakRun(new XElement(W + "lastRenderedPageBreak"))],
                [new XElement(W + "r", new XElement(W + "lastRenderedPageBreak")), ColumnBreakRun()],
            })
            {
                var hinted = Layout(mode, 8000, leadingBreakRuns: breakRuns).Pages.Single();
                var hintedBand = hinted.ContinuousColumnBands.Single();
                var hintedLines = hinted.Items.OfType<DocxTextLineLayout>().ToDictionary(line => line.Text.TrimEnd());
                TestAssert.Equal(explicitLines.Count, hintedLines.Count);
                foreach (var (label, originalLine) in explicitLines)
                {
                    var hintedLine = hintedLines[label];
                    TestAssert.Equal((originalLine.X, originalLine.BaselineY), (hintedLine.X, hintedLine.BaselineY));
                    TestAssert.Equal(explicitBand.Contains(originalLine.SourceBlockIndex), hintedBand.Contains(hintedLine.SourceBlockIndex));
                }
            }

            foreach (XElement rejectedRun in new[]
            {
                ColumnBreakRun(new XElement(W + "lastRenderedPageBreak", new XAttribute(W + "val", "0"))),
                ColumnBreakRun(new XElement(W + "rPr", new XElement(W + "b"))),
            })
            {
                var fallback = Layout(mode, 8000, leadingBreakRuns: [rejectedRun]);
                TestAssert.Equal(2, fallback.Pages.Count);
                TestAssert.Equal(0, fallback.Pages[0].ContinuousColumnBands.Count);
                TestAssert.True(fallback.Pages[1].Items.OfType<DocxTextLineLayout>().Any(line => line.Text.TrimEnd() == "Later"),
                    "Malformed hints and formatted break runs retain the existing second-page continuation.");
            }

            var explicitOverflow = Layout(mode, 2240, leadingBreakRuns: [ColumnBreakRun()]);
            TestAssert.True(explicitOverflow.Pages.Count > 1, "A short frame cannot admit the authored break line.");
            TestAssert.Equal(0, explicitOverflow.Pages[0].ContinuousColumnBands.Count);
            TestAssert.True(explicitOverflow.Pages.SelectMany(p => p.Items).OfType<DocxTextLineLayout>().Any(line =>
                line.Text.TrimEnd() == "Later"), "The full-width continuation survives the fallback.");

            var noBalance = Layout(mode, 8000, noColumnBalance: true);
            TestAssert.Equal(2, noBalance.Pages.Count);
            TestAssert.True(noBalance.Pages.All(p => p.ContinuousColumnBands.Count == 0), "The compatibility setting disables balancing.");

            var shortPage = Layout(mode, 1350);
            TestAssert.True(shortPage.Pages.Count > 1, "A band that cannot fit uses page overflow.");
            TestAssert.Equal(0, shortPage.Pages[0].ContinuousColumnBands.Count);
            TestAssert.True(shortPage.Pages.SelectMany(p => p.Items).OfType<DocxTextLineLayout>().Any(line =>
                line.Text.TrimEnd() == "Later"), "The following section retains its text after overflow.");
        }

        static XElement ColumnBreakRun(params XElement[] precedingChildren) => new(W + "r",
            precedingChildren, new XElement(W + "br", new XAttribute(W + "type", "column")));

        static DocxLayout Layout(OoxPdfDocxMarkupMode mode, int height, bool noColumnBalance = false,
            int closingAfter = 0, int openingBefore = 240, XElement[]? leadingBreakRuns = null)
        {
            static XElement Node(string name, params (string Name, object Value)[] attributes) =>
                new(W + name, attributes.Select(attribute => new XAttribute(W + attribute.Name, attribute.Value)));

            XElement Section(bool continuous, bool twoColumns = false) => new(W + "sectPr",
                continuous ? Node("type", ("val", "continuous")) : null,
                Node("pgSz", ("w", 12240), ("h", height)),
                Node("pgMar", ("top", 240), ("bottom", 240), ("left", 720), ("right", 720)),
                twoColumns ? Node("cols", ("num", 2), ("space", 360)) : null);
            XElement Paragraph(string text, int before = 0, int after = 0, XElement? section = null, XElement[]? leadingRuns = null) => new(W + "p",
                new XElement(W + "pPr", Node("spacing", ("before", before), ("after", after), ("line", 240), ("lineRule", "exact")), section),
                leadingRuns,
                new XElement(W + "r", new XElement(W + "t", text)));
            var parts = new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/_rels/document.xml.rels"] = """
                    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="settings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
                    </Relationships>
                    """,
                ["word/settings.xml"] = new XElement(W + "settings", new XElement(W + "compat",
                    Node("noColumnBalance", ("val", noColumnBalance ? 1 : 0)))).ToString(SaveOptions.DisableFormatting),
                ["word/document.xml"] = new XElement(W + "document", new XElement(W + "body",
                    Paragraph("Earlier", after: 480, section: Section(false)), Paragraph("Left one", before: openingBefore),
                    Paragraph("Left two"), Paragraph("Right one"),
                    Paragraph("Right two", leadingRuns: leadingBreakRuns),
                    Paragraph("Right three", after: closingAfter, section: Section(true, twoColumns: true)), Paragraph("Later", before: 240),
                    Section(true))).ToString(SaveOptions.DisableFormatting),
            };
            using var input = TestFixtures.CreateZipPackage(parts);
            return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(DocxTests.ReadDocx(input, mode), new DocxTests.FamilyWidthTextMeasurer(), default);
        }
    }

    public static void DocxPageStartedColumnsBalanceBeforeAnEmptyContinuousSection()
    {
        foreach (var mode in Modes)
        {
            var balanced = Layout(mode, "continuous").Pages.Single();
            var lines = balanced.Items.OfType<DocxTextLineLayout>().Where(line => line.Text.StartsWith("Page", StringComparison.Ordinal))
                .ToDictionary(line => line.Text.TrimEnd()[^1]);
            TestAssert.Equal(6, lines.Count);
            foreach (char label in "125")
                TestAssert.Equal(balanced.ColumnFrames[0].X, lines[label].X);
            foreach (char label in "346")
                TestAssert.Equal(balanced.ColumnFrames[1].X, lines[label].X);
            var mark = (DocxTextLineLayout)balanced.Items[^1];
            TestAssert.True(string.IsNullOrWhiteSpace(mark.Text) && mark.X == balanced.ColumnFrames[0].X &&
                mark.BaselineY < lines['6'].BaselineY, "The terminal mark follows the balanced region in the first column.");
            var completedBand = balanced.ContinuousColumnBands.Single(band => band.Contains(lines['6'].SourceBlockIndex));
            TestAssert.True(completedBand.Contains(lines['1'].SourceBlockIndex) &&
                !completedBand.Contains(mark.SourceBlockIndex) &&
                balanced.ContinuousColumnBands.Any(band => band.Contains(mark.SourceBlockIndex)),
                "The balanced labels and terminal mark retain their respective section bands.");

            var sequential = Layout(mode, "continuous", noBalance: true).Pages.Single();
            TestAssert.True(sequential.Items.OfType<DocxTextLineLayout>().All(line => line.X == sequential.ColumnFrames[0].X),
                "The empty compatible section stays on the page with column balancing disabled.");
            TestAssert.Equal(2, Layout(mode, "nextPage").Pages.Count);
            TestAssert.Equal(2, Layout(mode, "continuous", finalHeight: 16000).Pages.Count);
        }

        static DocxLayout Layout(OoxPdfDocxMarkupMode mode, string type, bool noBalance = false, int finalHeight = 15840)
        {
            XElement Section(int height, string? start = null) => new(W + "sectPr",
                start is null ? null : new XElement(W + "type", new XAttribute(W + "val", start)),
                new XElement(W + "pgSz", new XAttribute(W + "w", 12240), new XAttribute(W + "h", height)),
                new XElement(W + "pgMar", new XAttribute(W + "top", 1440), new XAttribute(W + "bottom", 1440),
                    new XAttribute(W + "left", 1440), new XAttribute(W + "right", 1440)),
                new XElement(W + "cols", new XAttribute(W + "num", 2), new XAttribute(W + "space", 720)));
            XElement Tabs() => new(W + "tabs", new XElement(W + "tab", new XAttribute(W + "val", "right"),
                new XAttribute(W + "leader", "dot"), new XAttribute(W + "pos", 4306)));
            XElement Label(char number) => new(W + "r", new XElement(W + "t", "Page"), new XElement(W + "tab"), new XElement(W + "t", number));
            XElement Paragraph(XElement? section, params XElement[] runs) =>
                new(W + "p", new XElement(W + "pPr", Tabs(), section), runs);
            var parts = new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/_rels/document.xml.rels"] = """
                    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="settings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
                    </Relationships>
                    """,
                ["word/settings.xml"] = new XElement(W + "settings", noBalance ?
                    new XElement(W + "compat", new XElement(W + "noColumnBalance")) : null).ToString(SaveOptions.DisableFormatting),
                ["word/document.xml"] = new XElement(W + "document", new XElement(W + "body",
                    Paragraph(null, Label('1')), Paragraph(null, Label('2'), new XElement(W + "r", new XElement(W + "br")), Label('5')),
                    Paragraph(null, Label('3')), Paragraph(null, Label('4')),
                    Paragraph(Section(15840), Label('6'), new XElement(W + "r", new XElement(W + "br"))),
                    Paragraph(null), Section(finalHeight, type))).ToString(SaveOptions.DisableFormatting)
            };
            using var input = TestFixtures.CreateZipPackage(parts);
            return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(DocxTests.ReadDocx(input, mode), new DocxTests.FamilyWidthTextMeasurer(), default);
        }
    }

    public static void DocxBalancedColumnsKeepIncomingColumnBreakMarks()
    {
        foreach (var mode in Modes)
        {
            var pages = Layout(mode).Pages;
            TestAssert.Equal(2, pages.Count);
            var first = pages[0];
            TestAssert.Equal(3, first.ContinuousColumnBands.Count);
            var lines = first.Items.OfType<DocxTextLineLayout>().Where(line => !string.IsNullOrWhiteSpace(line.Text))
                .ToDictionary(line => line.Text.TrimEnd());
            double left = first.ColumnFrames[0].X;
            for (int i = 0; i < first.ContinuousColumnBands.Count; i++)
            {
                string example = ((char)('A' + i)).ToString();
                var band = first.ContinuousColumnBands[i];
                var before = lines[example + " before"];
                var after = lines[example + " after"];
                TestAssert.Equal(left, before.X);
                TestAssert.Equal(band.Columns[1].X, after.X);
                TestAssert.Equal(12d, before.BaselineY - after.BaselineY);
                TestAssert.True(band.Contains(before.SourceBlockIndex) && band.Contains(after.SourceBlockIndex),
                    "Both visible labels must keep their authored two-column band.");
            }
            TestAssert.Equal(left, lines["D caption"].X);
            TestAssert.Equal(12d, lines["C after"].BaselineY - lines["D caption"].BaselineY);
            TestAssert.Equal("D body", pages[1].Items.OfType<DocxTextLineLayout>().Single().Text.TrimEnd());

            var fallback = Layout(mode, formattedTerminalBreak: true).Pages;
            TestAssert.Equal(1, fallback[0].ContinuousColumnBands.Count);
            TestAssert.True(fallback.Skip(1).SelectMany(page => page.Items).OfType<DocxTextLineLayout>()
                .Any(line => line.Text.TrimEnd() == "B after"), "A formatted terminal break retains the sequential fallback.");
        }

        static DocxLayout Layout(OoxPdfDocxMarkupMode mode, bool formattedTerminalBreak = false)
        {
            XElement Section(bool continuous, bool twoColumns = false) => new(W + "sectPr",
                AttrNode("type", ("val", continuous ? "continuous" : "nextPage")),
                AttrNode("pgSz", ("w", 12240), ("h", 8000)),
                AttrNode("pgMar", ("top", 240), ("bottom", 240), ("left", 720), ("right", 720)),
                twoColumns ? AttrNode("cols", ("num", 2), ("space", 360)) : null);
            XElement Paragraph(string? text, XElement? section = null, XElement? breakRun = null, bool pageBreak = false) =>
                new(W + "p",
                    new XElement(W + "pPr", pageBreak ? new XElement(W + "pageBreakBefore") : null,
                        AttrNode("spacing", ("before", 0), ("after", 0), ("line", 240), ("lineRule", "exact")), section),
                    text is null ? null : new XElement(W + "r", new XElement(W + "t", text)), breakRun);
            XElement BreakRun(bool hint = false, bool format = false) => new(W + "r",
                format ? new XElement(W + "rPr", new XElement(W + "b")) : null,
                AttrNode("br", ("type", "column")), hint ? new XElement(W + "lastRenderedPageBreak") : null);

            XElement body = new(W + "body",
                Paragraph("A caption", Section(continuous: false)),
                Paragraph("A before"), Paragraph(null, breakRun: BreakRun()),
                Paragraph("A after", Section(continuous: true, twoColumns: true)),
                Paragraph("B caption", Section(continuous: true)),
                Paragraph("B before", breakRun: BreakRun(format: formattedTerminalBreak)),
                Paragraph("B after", Section(continuous: true, twoColumns: true)),
                Paragraph("C caption", Section(continuous: true)),
                Paragraph("C before"), Paragraph(null, breakRun: BreakRun(hint: true)),
                Paragraph("C after", Section(continuous: true, twoColumns: true)),
                Paragraph("D caption", Section(continuous: true)),
                Paragraph("D body", pageBreak: true), Section(continuous: false));
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/document.xml"] = new XElement(W + "document", body).ToString(SaveOptions.DisableFormatting),
            });
            return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(DocxTests.ReadDocx(input, mode), new DocxTests.FamilyWidthTextMeasurer(), default);

            static XElement AttrNode(string name, params (string Name, object Value)[] attributes) =>
                new(W + name, attributes.Select(attribute => new XAttribute(W + attribute.Name, attribute.Value)));
        }
    }

    public static void DocxStreamedContinuousColumnsBalanceOnlyTheRemainingSource()
    {
        foreach (var mode in Modes)
        {
            var layout = Layout(mode);
            TestAssert.Equal(2, layout.Pages.Count);
            var first = layout.Pages[0];
            var last = layout.Pages[1];
            TestAssert.Equal(1, first.ColumnFrames.Count);
            var openingBand = first.ContinuousColumnBands.Single();
            TestAssert.Equal(2, last.ColumnFrames.Count);
            var left = first.ColumnFrames[0].X;
            var right = openingBand.Columns[1].X;
            VerifyBand(first, firstNumber: 1, total: 8, leftCount: 4, left, right);
            var ending = VerifyBand(last, firstNumber: 9, total: 12, leftCount: 6, left, right);
            var note = last.Items.OfType<DocxTextLineLayout>().Single(line => line.Text.TrimEnd() == "Closing");
            TestAssert.Equal(left, note.X);
            TestAssert.Equal(12d, ending.Min(line => line.BaselineY) - note.BaselineY);
            var resumed = last.ContinuousColumnBands.Single(band => band.Contains(note.SourceBlockIndex));
            TestAssert.Equal(1, resumed.Columns.Count);
            TestAssert.Equal(first.ColumnFrames[0].Width, resumed.Columns[0].Width);

            var unequal = Layout(mode, unequal: true);
            TestAssert.True(unequal.Pages.All(page => page.ContinuousColumnBands.Count == 0),
                "A different effective grid stays on the existing section fallback.");
            var authoredPageStart = Layout(mode, forceClosingPage: true);
            TestAssert.True(authoredPageStart.Pages.All(page => page.ContinuousColumnBands.Count == 0),
                "The explicit page-start return keeps its existing pagination.");

            var unsplit = Layout(mode, lineCount: 9, widowControl: false);
            TestAssert.Equal(2, unsplit.Pages.Count);
            var remaining = unsplit.Pages[1].Items.OfType<DocxTextLineLayout>().ToArray();
            TestAssert.Equal(2, remaining.Length);
            TestAssert.Equal("Line 09", remaining[0].Text.TrimEnd());
            TestAssert.Equal("Closing", remaining[1].Text.TrimEnd());
            TestAssert.Equal(left, remaining[0].X);
            TestAssert.Equal(left, remaining[1].X);
            TestAssert.Equal(12d, remaining[0].BaselineY - remaining[1].BaselineY);
            TestAssert.True(unsplit.Pages[1].ContinuousColumnBands.Any(band => band.Columns.Count == 1 &&
                band.Contains(remaining[1].SourceBlockIndex)), "A fitting unsplit suffix leaves space for the full-width return.");
        }

        static DocxTextLineLayout[] VerifyBand(DocxLayoutPage page, int firstNumber, int total, int leftCount, double left, double right)
        {
            var lines = page.Items.OfType<DocxTextLineLayout>().Where(line => line.Text.StartsWith("Line ", StringComparison.Ordinal)).ToArray();
            TestAssert.Equal(total, lines.Length);
            for (int i = 0; i < lines.Length; i++)
            {
                TestAssert.Equal($"Line {firstNumber + i:D2}", lines[i].Text.TrimEnd());
                TestAssert.Equal(i < leftCount ? left : right, lines[i].X);
            }
            TestAssert.Equal(lines[0].BaselineY, lines[leftCount].BaselineY);
            return lines;
        }

        static DocxLayout Layout(OoxPdfDocxMarkupMode mode, bool unequal = false, bool forceClosingPage = false,
            int lineCount = 20, bool? widowControl = null)
        {
            static XElement Node(string name, params (string Name, object Value)[] attributes) =>
                new(W + name, attributes.Select(attribute => new XAttribute(W + attribute.Name, attribute.Value)));

            XElement Section(bool continuous, XElement? columns = null) => new(W + "sectPr",
                continuous ? Node("type", ("val", "continuous")) : null,
                Node("pgSz", ("w", 12240), ("h", 2400)),
                Node("pgMar", ("top", 240), ("bottom", 240), ("left", 720), ("right", 720)), columns);
            XElement Paragraph(IEnumerable<string> lines, int after = 0, XElement? section = null, bool pageStart = false) => new(W + "p",
                new XElement(W + "pPr", Node("spacing", ("before", 0), ("after", after), ("line", 240), ("lineRule", "exact")),
                    pageStart ? Node("pageBreakBefore") : null,
                    widowControl is { } enabled ? Node("widowControl", ("val", enabled ? 1 : 0)) : null, section),
                new XElement(W + "r", lines.SelectMany((text, index) => index == 0
                    ? new[] { new XElement(W + "t", text) } : new[] { Node("br"), new XElement(W + "t", text) })));
            XElement columns = Node("cols", ("num", 2), ("space", 360), ("equalWidth", unequal ? 0 : 1));
            if (unequal)
                columns.Add(Node("col", ("w", 3000), ("space", 360)), Node("col", ("w", 7440)));
            var parts = new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/document.xml"] = new XElement(W + "document", new XElement(W + "body",
                    Paragraph(["Earlier one", "Earlier two", "Earlier three"], after: 240, section: Section(false)),
                    Paragraph(Enumerable.Range(1, lineCount).Select(i => $"Line {i:D2}"), section: Section(true, columns)),
                    Paragraph(["Closing"], pageStart: forceClosingPage), Section(true))).ToString(SaveOptions.DisableFormatting),
            };
            using var input = TestFixtures.CreateZipPackage(parts);
            return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(DocxTests.ReadDocx(input, mode), new DocxTests.FamilyWidthTextMeasurer(), default);
        }
    }

    public static void DocxPageStartedColumnsCloseContinuouslyWithInheritedStories()
    {
        foreach (var mode in Modes)
        {
            foreach (int lineCount in new[] { 6, 24 })
            {
                var pages = Layout(mode, lineCount).Pages;
                TestAssert.Equal(lineCount == 6 ? 2 : 3, pages.Count);
                var last = pages[^1];
                var lines = last.Items.OfType<DocxTextLineLayout>().ToArray();
                TestAssert.Equal(7, lines.Length);
                for (int i = 0; i < 6; i++)
                {
                    TestAssert.Equal($"Column {lineCount - 5 + i:D2}", lines[i].Text.TrimEnd());
                    TestAssert.Equal(last.ColumnFrames[i / 3].X, lines[i].X);
                }
                TestAssert.Equal(lines[0].BaselineY, lines[3].BaselineY);
                TestAssert.Equal("Closing body", lines[6].Text.TrimEnd());
                TestAssert.Equal(last.ColumnFrames[0].X, lines[6].X);
                TestAssert.Equal(12d, lines[5].BaselineY - lines[6].BaselineY);
                TestAssert.True(last.ContinuousColumnBands.Any(band => band.Columns.Count == 1 &&
                    band.Contains(lines[6].SourceBlockIndex)), "The closing paragraph owns a full-width frame below the columns.");
                TestAssert.True(last.StaticTextLines.Any(line => line.Text.TrimEnd() == "SECOND SECTION DEFAULT") &&
                    last.StaticTextLines.Any(line => line.Text.TrimEnd() == "INHERITED FOOTER"),
                    "The open sheet retains its inherited header and footer.");
            }

            foreach (var control in new[] { Layout(mode, 24, close: "nextPage"),
                         Layout(mode, 24, closeHeight: 3840), Layout(mode, 24, noColumnBalance: true) })
            {
                TestAssert.Equal(4, control.Pages.Count);
                TestAssert.Equal("Closing body", control.Pages[^1].Items.OfType<DocxTextLineLayout>().Single().Text.TrimEnd());
                TestAssert.True(control.Pages.All(page => page.ContinuousColumnBands.Count == 0),
                    "A physical break, a different sheet or disabled balancing retains ordinary page flow.");
            }
        }

        static DocxLayout Layout(OoxPdfDocxMarkupMode mode, int lineCount, string close = "continuous",
            int closeHeight = 3600, bool noColumnBalance = false)
        {
            DocxLayout? result = null;
            WithMutation("two-default", (parts, xml) =>
            {
                XElement body = xml.Root!.Element(W + "body")!;
                var opening = body.Elements(W + "p").First();
                var openingSection = opening.Element(W + "pPr")!.Element(W + "sectPr")!;
                var columns = body.Element(W + "sectPr")!;
                foreach (var section in new[] { openingSection, columns })
                {
                    section.Element(W + "pgSz")!.SetAttributeValue(W + "h", 3600);
                    section.Element(W + "pgMar")!.ReplaceAttributes(new XAttribute(W + "top", 720),
                        new XAttribute(W + "bottom", 720), new XAttribute(W + "left", 1440), new XAttribute(W + "right", 1440),
                        new XAttribute(W + "header", 180), new XAttribute(W + "footer", 180));
                }
                AddFooter(parts, columns, "default", "INHERITED FOOTER");
                var closing = new XElement(columns);
                closing.Elements(W + "headerReference").Remove();
                closing.Elements(W + "footerReference").Remove();
                closing.Element(W + "type")!.SetAttributeValue(W + "val", close);
                closing.Element(W + "pgSz")!.SetAttributeValue(W + "h", closeHeight);
                columns.Add(new XElement(W + "cols", new XAttribute(W + "num", 2), new XAttribute(W + "space", 720)));
                body.ReplaceNodes(opening, Enumerable.Range(1, lineCount).Select(index =>
                    Line($"Column {index:D2}", index == lineCount ? columns : null)), Line("Closing body"), closing);
                if (noColumnBalance)
                {
                    var settings = XDocument.Parse(Encoding.UTF8.GetString(parts["word/settings.xml"]));
                    XElement root = settings.Root!;
                    var compatibility = root.Element(W + "compat");
                    if (compatibility is null) root.Add(compatibility = new XElement(W + "compat"));
                    compatibility.SetElementValue(W + "noColumnBalance", string.Empty);
                    parts["word/settings.xml"] = Encoding.UTF8.GetBytes(settings.ToString());
                }
            }, path => result = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(DocxTests.ReadDocx(path, mode), new DocxTests.FamilyWidthTextMeasurer(), default));
            return result!;
        }

        static XElement Line(string text, XElement? section = null) => new(W + "p",
            new XElement(W + "pPr", new XElement(W + "spacing", new XAttribute(W + "before", 0),
                new XAttribute(W + "after", 0), new XAttribute(W + "line", 240), new XAttribute(W + "lineRule", "exact")), section),
            new XElement(W + "r", new XElement(W + "t", text)));
    }

    public static void DocxSectionNavigationKeepsIndependentWordControlContent()
    {
        foreach (var mode in Modes)
        foreach (string id in new[] { "single-title", "two-title", "two-default", "bookmark-before", "bookmark-after", "bookmark-empty" })
        {
            var document = DocxTests.ReadDocx(Case(id), mode);
            PdfPage[] pages = Renderer(mode).RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(id == "single-title" ? 1 : 2, pages.Length);
            if (id.StartsWith("bookmark-", StringComparison.Ordinal))
            {
                var link = pages[0].Annotations.Single();
                TestAssert.True(link.Destination is { PageIndex: 1 }, "All three independently exported bookmark controls must retain their incoming GoTo.");
                TestAssert.Contains("TARGET PARAGRAPH", Text(pages[1]));
            }
            else
            {
                string header = id == "two-default" ? "SECOND SECTION DEFAULT" : "SECOND SECTION FIRST";
                TestAssert.Contains(header, Text(pages[^1]));
                if (pages.Length == 2) TestAssert.Contains("FIRST SECTION DEFAULT", Text(pages[0]));
                TestAssert.Contains("SECTION TWO", Text(pages[^1]));
            }
        }
    }

    public static void DocxNextPageSectionReusesTheSheetOpenedByAnAdjacentBreak()
    {
        const string outgoingBody = "OUTGOING BODY";
        foreach (var mode in Modes)
        foreach (bool separateBlankParagraph in new[] { false, true })
        WithMutation("two-default", (_, xml) =>
        {
            XElement body = xml.Root!.Element(W + "body")!;
            XElement closing = body.Elements(W + "p").First();
            XElement properties = closing.Element(W + "pPr")!;
            XElement outgoing = properties.Element(W + "sectPr")!;
            properties.ReplaceNodes(outgoing);
            closing.Elements(W + "r").Remove();
            closing.AddBeforeSelf(Paragraph(outgoingBody),
                new XElement(W + "p", new XElement(W + "r", new XElement(W + "br", new XAttribute(W + "type", "page")))));
            if (separateBlankParagraph) closing.AddBeforeSelf(new XElement(W + "p"));
        }, path =>
        {
            PdfPage[] pages = Render(path, mode);
            TestAssert.Equal(separateBlankParagraph ? 3 : 2, pages.Length);
            TestAssert.Contains(outgoingBody, Text(pages[0]));
            TestAssert.Contains("FIRST SECTION DEFAULT", Text(pages[0]));
            TestAssert.Contains("SECTION TWO", Text(pages[^1]));
            TestAssert.Contains("SECOND SECTION DEFAULT", Text(pages[^1]));
            if (separateBlankParagraph)
            {
                TestAssert.Contains("FIRST SECTION DEFAULT", Text(pages[1]));
                TestAssert.DoesNotContain("SECTION TWO", Text(pages[1]));
            }
        });
    }

    public static void DocxNextPageSectionDoesNotSpillAnEmptyClosingCarrier()
    {
        const string tableText = "OUTGOING TABLE";
        const string closingText = "VISIBLE CLOSING LINE";
        foreach (var mode in Modes)
        foreach (bool visibleClosingLine in new[] { false, true })
        WithMutation("two-default", (_, xml) =>
        {
            XElement body = xml.Root!.Element(W + "body")!;
            var closing = body.Elements(W + "p").First();
            var properties = closing.Element(W + "pPr")!;
            var outgoing = properties.Element(W + "sectPr")!;
            var incoming = body.Element(W + "sectPr")!;

            // The body is 106pt high. The exact 90pt row fits, leaving too
            // little room for a 32pt closing line before the next section.
            foreach (var section in new[] { outgoing, incoming })
                section.Element(W + "pgSz")!.SetAttributeValue(W + "h", 5000);
            properties.AddFirst(new XElement(W + "spacing", new XAttribute(W + "before", 0), new XAttribute(W + "after", 0),
                new XAttribute(W + "line", 640), new XAttribute(W + "lineRule", "exact")));
            closing.Elements(W + "r").Remove();
            if (visibleClosingLine)
                closing.Add(new XElement(W + "r", new XElement(W + "t", closingText)));
            closing.AddBeforeSelf(new XElement(W + "tbl",
                new XElement(W + "tblPr", new XElement(W + "tblW", new XAttribute(W + "w", 3600), new XAttribute(W + "type", "dxa"))),
                new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", 3600))),
                new XElement(W + "tr", new XElement(W + "trPr", new XElement(W + "cantSplit"),
                    new XElement(W + "trHeight", new XAttribute(W + "val", 1800), new XAttribute(W + "hRule", "exact"))),
                    new XElement(W + "tc", Paragraph(tableText)))));
        }, path =>
        {
            PdfPage[] pages = Render(path, mode);
            int expected = visibleClosingLine ? 3 : 2;
            TestAssert.True(pages.Length == expected,
                $"The {(visibleClosingLine ? "visible closing line" : "empty section carrier")} in {mode} should produce {expected} pages, saw {pages.Length}.");
            TestAssert.Contains(tableText, Text(pages[0]));
            TestAssert.Contains("FIRST SECTION DEFAULT", Text(pages[0]));
            TestAssert.DoesNotContain("SECTION TWO", Text(pages[0]));
            TestAssert.Contains("SECOND SECTION DEFAULT", Text(pages[^1]));
            TestAssert.Contains("SECTION TWO", Text(pages[^1]));
            if (visibleClosingLine)
            {
                TestAssert.Contains(closingText, Text(pages[1]));
                TestAssert.Contains("FIRST SECTION DEFAULT", Text(pages[1]));
                TestAssert.DoesNotContain("SECTION TWO", Text(pages[1]));
            }
        });
    }



    public static void DocxFooterFlowTableReservesCenteredTopBorder()
    {
        const string footerLabel = "FOOTER ROW", bodyLabel = "Tagged gypsy";
        foreach (var mode in Modes)
        {
            PdfPage[] crossing = RenderTable("top", 528);
            PdfPage fitting = RenderTable("top", 510).Single();
            PdfPage borderless = RenderTable(null, 528).Single();
            PdfPage[] bottom = RenderTable("bottom", 528);
            PdfPage legacy = RenderTable("top", 528, compatibility: 14).Single();

            TestAssert.Equal(2, crossing.Length);
            TestAssert.Equal(2, bottom.Length);
            var stored = RenderTable("top", 528, storeInContentControl: true);
            TestAssert.True(crossing.Select(page => page.Content).SequenceEqual(stored.Select(page => page.Content)),
                "Storing the table in a content control preserves the centered stroke and the body page break.");
            TestAssert.DoesNotContain(bodyLabel, Text(crossing[0]));
            PortableRenderingTests.ReadPaintedSourceLabel(crossing[1], bodyLabel);
            PortableRenderingTests.ReadPaintedSourceLabel(fitting, bodyLabel);
            PortableRenderingTests.ReadPaintedSourceLabel(borderless, bodyLabel);
            PortableRenderingTests.ReadPaintedSourceLabel(legacy, bodyLabel);

            var fittingBorder = DocxParagraphShadingTests.ReadRectangles(fitting.Content).Single(r => r.Color == "FF0088");
            foreach (PdfPage page in crossing.Append(fitting))
            {
                var rectangles = DocxParagraphShadingTests.ReadRectangles(page.Content);
                var cell = rectangles.Single(r => r.Color == "C0E0F0");
                var border = rectangles.Single(r => r.Color == "FF0088");
                TestAssert.Equal(fittingBorder, border);
                TestAssert.True(Math.Abs(cell.Y + cell.Height - (border.Y + border.Height / 2d)) < .01d,
                    "The visible stroke is centered on the measured row edge.");
                TestAssert.Equal(PortableRenderingTests.ReadPaintedSourceLabel(legacy, footerLabel)[0].Origin,
                    PortableRenderingTests.ReadPaintedSourceLabel(page, footerLabel)[0].Origin);
            }

            var bottomRects = DocxParagraphShadingTests.ReadRectangles(bottom[0].Content);
            var bottomCell = bottomRects.Single(r => r.Color == "C0E0F0");
            TestAssert.Equal(bottomCell.Y, bottomRects.Single(r => r.Color == "FF0088").Y);
            var legacyRects = DocxParagraphShadingTests.ReadRectangles(legacy.Content);
            var legacyCell = legacyRects.Single(r => r.Color == "C0E0F0");
            var legacyBorder = legacyRects.Single(r => r.Color == "FF0088");
            TestAssert.True(Math.Abs(legacyCell.Y + legacyCell.Height - legacyBorder.Y - legacyBorder.Height) < .01d,
                "The control remains entirely inside the row.");

            PdfPage[] RenderTable(string? edge, int filler, int compatibility = 15, bool storeInContentControl = false)
            {
                PdfPage[] pages = [];
                WithMutation("two-default", (parts, xml) =>
                {
                    var settings = XDocument.Parse(Encoding.UTF8.GetString(parts["word/settings.xml"]));
                    settings.Root!.Elements(W + "compat").Remove();
                    settings.Root.Add(new XElement(W + "compat", new XElement(W + "compatSetting",
                        new XAttribute(W + "name", "compatibilityMode"), new XAttribute(W + "val", compatibility),
                        new XAttribute(W + "uri", "http://schemas.microsoft.com/office/word"))));
                    parts["word/settings.xml"] = Encoding.UTF8.GetBytes(settings.ToString());
                    var section = new XElement(W + "sectPr",
                        new XElement(W + "footerReference", new XAttribute(W + "type", "default"), new XAttribute(R + "id", "footer-test")),
                        Node("pgSz", ("w", 12240), ("h", 15840)),
                        Node("pgMar", ("top", 1440), ("bottom", 1440), ("left", 1440), ("right", 1440), ("header", 720), ("footer", 720)));
                    xml.Root!.Element(W + "body")!.ReplaceNodes(Line("PRECEDING BODY", filler), Line(bodyLabel, 12), section);
                    var cellProperties = new XElement(W + "tcPr", new XElement(W + "shd",
                        new XAttribute(W + "val", "clear"), new XAttribute(W + "fill", "C0E0F0")));
                    if (edge is not null)
                        cellProperties.AddFirst(new XElement(W + "tcBorders", new XElement(W + edge,
                            new XAttribute(W + "val", "single"), new XAttribute(W + "sz", 96), new XAttribute(W + "color", "FF0088"))));
                    var table = new XElement(W + "tbl", new XElement(W + "tblPr",
                        new XElement(W + "tblW", new XAttribute(W + "w", 9360), new XAttribute(W + "type", "dxa")),
                        new XElement(W + "tblLayout", new XAttribute(W + "type", "fixed")),
                        new XElement(W + "tblCellMar", new[] { "top", "bottom", "left", "right" }.Select(side =>
                            new XElement(W + side, new XAttribute(W + "w", 0), new XAttribute(W + "type", "dxa"))))),
                        new XElement(W + "tblGrid", Node("gridCol", ("w", 9360))),
                        new XElement(W + "tr", new XElement(W + "trPr", new XElement(W + "trHeight",
                            new XAttribute(W + "val", 2880), new XAttribute(W + "hRule", "exact"))),
                            new XElement(W + "tc", cellProperties, Line(footerLabel, 12))));
                    XElement footerBody = storeInContentControl
                        ? new XElement(W + "sdt", new XElement(W + "sdtPr"), new XElement(W + "sdtContent", table))
                        : table;
                    AddStoryPart(parts, "footer-test", "footer", new XElement(W + "ftr", footerBody));
                }, path => pages = Render(path, mode, new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                    mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                        OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)));
                return pages;
            }
        }

        static XElement Node(string name, params (string Name, int Value)[] attributes) =>
            new(W + name, attributes.Select(value => new XAttribute(W + value.Name, value.Value)));

        static XElement Line(string text, int height) => new(W + "p",
            new XElement(W + "pPr", Node("widowControl", ("val", 0)), new XElement(W + "spacing",
                new XAttribute(W + "before", 0), new XAttribute(W + "after", 0),
                new XAttribute(W + "line", height * 20), new XAttribute(W + "lineRule", "exact"))),
            new XElement(W + "r", new XElement(W + "rPr", Node("sz", ("val", 20))), new XElement(W + "t", text)));
    }

    public static void DocxStackedContinuousSectionMarksStopAtPhysicalPageBottom()
    {
        const string firstLabel = "START BODY", finalLabel = "END BODY", visibleLabel = "VISIBLE CARRIER";
        var section = XElement.Parse($"""
            <w:sectPr xmlns:w="{W}"><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840"/>
              <w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440" w:header="720" w:footer="720" w:gutter="0"/>
            </w:sectPr>
            """);
        foreach (var mode in Modes)
        {
            foreach (int count in new[] { 50, 100, 200 })
            {
                PdfPage[] pages = RenderMarks(count, continuous: true);
                TestAssert.Equal(2, pages.Length);
                var start = PortableRenderingTests.ReadPaintedSourceLabel(pages[0], firstLabel);
                var end = PortableRenderingTests.ReadPaintedSourceLabel(pages[1], finalLabel);
                TestAssert.Equal(start[0].Origin.Y, end[0].Origin.Y);
                TestAssert.DoesNotContain(finalLabel, Text(pages[0]));
            }

            // Ordinary empty paragraphs can fill later pages. Visible section
            // carriers preserve each authored paragraph and its flow.
            PdfPage[] empty = RenderMarks(200, continuous: false);
            TestAssert.True(empty.Length > 2, "Ordinary empty paragraphs continue on later pages.");
            PortableRenderingTests.ReadPaintedSourceLabel(empty[^1], finalLabel);
            PdfPage[] visible = RenderMarks(100, continuous: true, visibleLabel);
            PdfPage[] ordinary = RenderMarks(100, continuous: false, visibleLabel);
            TestAssert.Equal(ordinary.Length, visible.Length);
            TestAssert.Equal(100, visible.Sum(page => Text(page).Split(visibleLabel, StringSplitOptions.None).Length - 1));
            TestAssert.True(visible.Select(page => page.Content).SequenceEqual(ordinary.Select(page => page.Content)),
                "Visible continuous carriers preserve the same page paint as ordinary paragraphs.");

            PdfPage[] RenderMarks(int count, bool continuous, string? text = null)
            {
                PdfPage[] pages = [];
                WithMutation("two-default", (parts, xml) =>
                {
                    parts["word/styles.xml"] = Encoding.UTF8.GetBytes($"""
                        <w:styles xmlns:w="{W}"><w:docDefaults><w:pPrDefault><w:pPr>
                          <w:spacing w:before="0" w:after="0" w:line="260" w:lineRule="exact"/>
                        </w:pPr></w:pPrDefault></w:docDefaults></w:styles>
                        """);
                    XElement body = xml.Root!.Element(W + "body")!;
                    var mark = text is null ? new XElement(W + "p") : Paragraph(text);
                    if (continuous) mark.AddFirst(new XElement(W + "pPr", new XElement(section)));
                    body.ReplaceNodes(Paragraph(firstLabel), Enumerable.Range(0, count).Select(_ => new XElement(mark)),
                        Paragraph(finalLabel), new XElement(section));
                }, path => pages = Render(path, mode, new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                    mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                        OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)));
                return pages;
            }
        }
    }

    public static void DocxContinuousSectionKeepsItsPageBeforeLaterDrawingAndNoteOwners()
    {
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        string fixture = TestFixtures.PublicCasePath("TableGridOrigins/Containers/floating-table-ordered.docx");
        using var archive = ZipFile.OpenRead(fixture);
        using var xmlStream = archive.GetEntry("word/document.xml")!.Open();
        XElement drawingRun = XDocument.Load(xmlStream).Descendants(wp + "anchor").Single().Ancestors(W + "r").First();
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in Modes)
        foreach (bool hasPageStart in new[] { true, false })
        WithMutation("two-default", (parts, xml) =>
        {
            XElement body = xml.Root!.Element(W + "body")!;
            XElement terminal = body.Element(W + "sectPr")!;
            terminal.Elements(W + "headerReference").Remove();
            terminal.Element(W + "type")!.SetAttributeValue(W + "val", hasPageStart ? "nextPage" : "continuous");
            XElement opening = new(terminal);
            opening.Element(W + "type")!.Remove();
            XElement continuing = new(terminal);
            continuing.Element(W + "type")!.SetAttributeValue(W + "val", "continuous");
            XElement first = SectionRestartParagraph("EARLY FIRST SECTION");
            first.Element(W + "pPr")!.Add(opening);
            XElement second = SectionRestartParagraph("EARLY CONTINUOUS SECTION");
            second.Element(W + "pPr")!.Add(continuing);
            XElement later = SectionRestartParagraph("LATE DRAWING AND NOTE OWNER");
            var run = new XElement(drawingRun);
            var anchor = run.Descendants(wp + "anchor").Single();
            anchor.SetAttributeValue("layoutInCell", "0");
            anchor.Element(wp + "positionH")!.Element(wp + "posOffset")!.SetValue(250 * 12700);
            anchor.Descendants(W + "txbxContent").Single().ReplaceNodes(SectionRestartParagraph("LATE BOX"));
            later.Add(run, new XElement(W + "r", new XElement(W + "footnoteReference", new XAttribute(W + "id", 1))));
            AddStoryPart(parts, "separated-note", "footnotes", new XElement(W + "footnotes",
                new XElement(W + "footnote", new XAttribute(W + "id", 1), SectionRestartParagraph("LATE NOTE BODY"))));
            body.ReplaceNodes(first, second, later, terminal);
        }, path =>
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var pages = Render(path, mode, new DocxRenderer(fonts, mode, geometry));
            TestAssert.Contains("EARLY FIRST SECTION", Text(pages[0]));
            if (hasPageStart)
            {
                TestAssert.Equal(2, pages.Length);
                TestAssert.Contains("EARLY CONTINUOUS SECTION", Text(pages[0]));
                TestAssert.DoesNotContain("LATE DRAWING AND NOTE OWNER", Text(pages[0]));
            }
            else
            {
                TestAssert.DoesNotContain("EARLY CONTINUOUS SECTION", Text(pages[0]));
                TestAssert.Contains("EARLY CONTINUOUS SECTION", Text(pages[1]));
            }
            TestAssert.DoesNotContain("LATE BOX", Text(pages[0]));
            TestAssert.Contains("LATE BOX", Text(pages[^1]));
            TestAssert.Contains("LATE DRAWING AND NOTE OWNER", Text(pages[^1]));
            TestAssert.Contains("LATE NOTE BODY", Text(pages[^1]));
            TestAssert.True(pages[^1].Annotations.Any(annotation => annotation.Destination?.PageIndex == pages.Length - 1),
                "The late footnote still has a destination on its own page.");
        });
    }

    public static void DocxBodyLineGridUsesTheSourceSectionAndPreservesExactAndOptedOutLines()
    {
        foreach (var mode in Modes)
        WithMutation("two-default", (_, xml) =>
        {
            XElement body = xml.Root!.Element(W + "body")!;
            XElement terminal = body.Element(W + "sectPr")!;
            terminal.Element(W + "type")!.SetAttributeValue(W + "val", "continuous");
            terminal.Elements(W + "headerReference").Remove();
            XElement opening = new(terminal);
            opening.Add(new XElement(W + "docGrid", new XAttribute(W + "type", "lines"),
                new XAttribute(W + "linePitch", 400)));
            XElement carrier = GridBodyParagraph("LAST IN GRID");
            carrier.Element(W + "pPr")!.Add(opening);
            XElement exact = GridBodyParagraph("EXACT", lineRule: "exact");
            XElement optedOut = GridBodyParagraph("OPTED OUT");
            optedOut.Element(W + "pPr")!.Add(new XElement(W + "snapToGrid", new XAttribute(W + "val", 0)));
            body.ReplaceNodes(GridBodyParagraph("FIRST IN GRID"), GridBodyParagraph("SECOND IN GRID"),
                GridBodyParagraph(null), GridBodyParagraph(null, halfPoints: 60),
                exact, optedOut, carrier, GridBodyParagraph("OUTSIDE GRID"), terminal);
        }, path =>
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(new TestFaceFontResolver(), mode, geometry);
            var document = DocxTests.ReadDocx(path, mode);
            var page = renderer.InspectLayout(document).Pages.Single();
            var lines = page.Items.Where(item => item.SourceLineIndex == 0).OrderBy(item => item.SourceBlockIndex).ToArray();
            TestAssert.Equal(8, lines.Length);
            TestAssert.Equal(20d, lines[0].LineHeightPoints);
            TestAssert.Equal(20d, lines[1].LineHeightPoints);
            TestAssert.Equal(20d, lines[2].LineHeightPoints);
            TestAssert.Equal(40d, lines[3].LineHeightPoints);
            TestAssert.Equal(12d, lines[4].LineHeightPoints);
            TestAssert.Equal(lines[7].LineHeightPoints, lines[5].LineHeightPoints);
            TestAssert.True(lines[5].LineHeightPoints < 20d, "Opted-out and ungridded automatic lines use natural advance.");
            TestAssert.Equal(20d, lines[6].LineHeightPoints);
            var painted = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            PortableRenderingTests.ReadPaintedSourceLabel(painted, "LAST IN GRID");
            PortableRenderingTests.ReadPaintedSourceLabel(painted, "OUTSIDE GRID");
        });
    }

    public static void DocxBareBodyGridMarkKeepsPageWhenNaturalLineAndBaselineFit()
    {
        const double pitch = 40d;
        foreach (var mode in Modes)
        {
            foreach (string? markText in new[] { null, " " })
            {
                var tall = CheckFrame(markText, 5160, expectedMarkPage: 0);
                var shortFrame = CheckFrame(markText, 4560, expectedMarkPage: 1);
                TestAssert.True(shortFrame.MarkInset is > 4d and < 34d &&
                    Math.Abs(tall.MarkInset - shortFrame.MarkInset) < .001d,
                    "The natural mark uses the same snapped baseline inset. It fits in 34 pt and does not fit in 4 pt.");
                TestAssert.True(Math.Abs(shortFrame.SuccessorDepth - tall.SuccessorDepth - pitch) < .01d,
                    "The visible successor on page two moves by one complete grid slot when the mark turns.");

                var bookmarkedTall = CheckFrame(markText, 5160, expectedMarkPage: 0, bookmarked: true);
                var bookmarkedShort = CheckFrame(markText, 4560, expectedMarkPage: 1, bookmarked: true);
                TestAssert.Equal(tall.MarkInset, bookmarkedTall.MarkInset);
                TestAssert.Equal(shortFrame.MarkInset, bookmarkedShort.MarkInset);
                TestAssert.True(tall.Paint.SequenceEqual(bookmarkedTall.Paint) &&
                    shortFrame.Paint.SequenceEqual(bookmarkedShort.Paint),
                    "A zero-width bookmark adds no paint or position change on either side of the page boundary.");
            }

            (double MarkInset, double SuccessorDepth, string[] Paint) CheckFrame(string? markText, int pageHeightTwips,
                int expectedMarkPage, bool bookmarked = false)
            {
                (double MarkInset, double SuccessorDepth, string[] Paint) result = (0d, 0d, []);
                WithMutation("two-default", (_, xml) =>
                {
                    XElement body = xml.Root!.Element(W + "body")!;
                    XElement terminal = body.Element(W + "sectPr")!;
                    terminal.Elements(W + "headerReference").Remove();
                    terminal.Elements(W + "footerReference").Remove();
                    terminal.Element(W + "pgSz")!.SetAttributeValue(W + "h", pageHeightTwips);
                    XElement margins = terminal.Element(W + "pgMar")!;
                    margins.SetAttributeValue(W + "top", 1440);
                    margins.SetAttributeValue(W + "bottom", 1440);
                    terminal.SetElementValue(W + "docGrid", null);
                    terminal.Add(new XElement(W + "docGrid", new XAttribute(W + "type", "lines"),
                        new XAttribute(W + "linePitch", 800)));
                    XElement mark = GridBodyParagraph(markText);
                    if (bookmarked)
                        mark.Add(new XElement(W + "bookmarkStart", new XAttribute(W + "id", 9),
                            new XAttribute(W + "name", "GridMark")), new XElement(W + "bookmarkEnd", new XAttribute(W + "id", 9)));
                    XElement firstFiller = GridBodyParagraph("FIRST FILLER");
                    XElement sourceRun = firstFiller.Element(W + "r")!;
                    sourceRun.ReplaceWith(new XElement(W + "hyperlink", new XAttribute(W + "anchor", "GridMark"),
                        new XElement(sourceRun)));
                    body.ReplaceNodes(firstFiller, GridBodyParagraph("SECOND FILLER"),
                        mark, GridBodyParagraph("GRID SUCCESSOR"), terminal);
                }, path =>
                {
                    var geometry = mode == OoxPdfDocxMarkupMode.Final
                        ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                        : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
                    var renderer = new DocxRenderer(new TestFaceFontResolver(), mode, geometry);
                    var document = DocxTests.ReadDocx(path, mode);
                    var marks = ((DocxParagraphElement)document.BodyElements[2]).Paragraph.BookmarkAnchors;
                    TestAssert.Equal(bookmarked ? "GridMark" : "", string.Concat(marks.Select(anchor => anchor.Name)));
                    var layout = renderer.InspectLayout(document);
                    TestAssert.Equal(2, layout.Pages.Count);
                    var (pageIndex, mark) = layout.Pages.SelectMany((page, index) => page.Items
                        .Where(item => item.SourceBlockIndex == 2 && item.SourceLineIndex == 0)
                        .Select(item => (index, item))).Single();
                    TestAssert.True(pageIndex == expectedMarkPage,
                        $"{mode} mark length {markText?.Length ?? 0} in {pageHeightTwips} twips expected page {expectedMarkPage + 1}, got {pageIndex + 1}. Baseline {mark.Y} and line height {mark.LineHeightPoints}.");
                    TestAssert.Equal(pitch, mark.LineHeightPoints);
                    var firstPage = layout.Pages[0];
                    var markPage = layout.Pages[pageIndex];
                    var fillers = firstPage.Items.Where(item => item.SourceBlockIndex is 0 or 1 &&
                        item.SourceLineIndex == 0).ToArray();
                    TestAssert.Equal(2, fillers.Length);
                    TestAssert.True(fillers.All(item => item.LineHeightPoints == pitch), "Each filler owns one grid slot.");
                    double firstPageSlotTop = firstPage.Height - firstPage.MarginTop - 2d * pitch;
                    TestAssert.Equal(expectedMarkPage == 0 ? 34d : 4d, firstPageSlotTop - firstPage.MarginBottom);
                    double markSlotTop = pageIndex == 0 ? firstPageSlotTop : markPage.Height - markPage.MarginTop;
                    double markInset = markSlotTop - mark.Y;
                    TestAssert.True(firstPageSlotTop - pitch < firstPage.MarginBottom,
                        "The complete blank grid slot cannot fit on page one in either frame.");
                    TestAssert.Equal(expectedMarkPage == 0, firstPageSlotTop - markInset >= firstPage.MarginBottom);

                    var pages = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
                    TestAssert.Equal(2, pages.Length);
                    TestAssert.DoesNotContain("GRID SUCCESSOR", Text(pages[0]));
                    var successor = PortableRenderingTests.ReadPaintedSourceLabel(pages[1], "GRID SUCCESSOR")[0];
                    if (bookmarked)
                    {
                        TestAssert.True(pages[0].Annotations.Count == 1,
                            $"{mode}/{markText?.Length ?? 0}/{pageHeightTwips}: annotations per page {string.Join(',', pages.Select(page => page.Annotations.Count))}.");
                        var link = pages[0].Annotations[0];
                        TestAssert.True(link.Width > 0d && link.Height > 0d && link.Destination?.PageIndex == expectedMarkPage,
                            "The first filler links to the placed page of its grid mark.");
                        TestAssert.Equal(0, pages[1].Annotations.Count);
                    }
                    else
                    {
                        TestAssert.True(pages.All(page => page.Annotations.Count == 0),
                            "A missing bookmark target emits no annotation.");
                    }
                    result = (markInset, pages[1].Height - successor.Origin.Y, pages.Select(page => page.Content).ToArray());
                });
                return result;
            }
        }
    }

    private static XElement GridBodyParagraph(string? text, int halfPoints = 24, string lineRule = "auto")
    {
        var runProperties = new XElement(W + "rPr", new XElement(W + "sz", new XAttribute(W + "val", halfPoints)));
        var properties = new XElement(W + "pPr",
            new XElement(W + "spacing", new XAttribute(W + "line", 240), new XAttribute(W + "lineRule", lineRule),
                new XAttribute(W + "before", 0), new XAttribute(W + "after", 0)), runProperties);
        return new XElement(W + "p", properties, text is null ? null :
            new XElement(W + "r", new XElement(runProperties), new XElement(W + "t",
                new XAttribute(XNamespace.Xml + "space", "preserve"), text)));
    }

    public static void DocxBareContinuousSectionCarrierKeepsBodyAndFooterPageOwnership()
    {
        const string outgoingLabel = "OUTGOING BODY LINE", incomingLabel = "INCOMING BODY LINE", laterLabel = "NEXT BODY PAGE";
        const string oldFooter = "OUTGOING FOOTER", newFooter = "INCOMING FOOTER";
        const double linePitch = 13d;
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in Modes)
        {
            var renderer = new DocxRenderer(fonts, mode, mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            PdfPage[] visibleCarrier = Paint();
            PdfPage[] bareCarrier = Paint(separateCarrier: true);
            PdfPage[] ordinaryBlank = Paint(addOrdinaryBlank: true);
            PdfPage[] formattedCarrier = Paint(separateCarrier: true, explicitBefore: true);
            foreach (var pages in new[] { visibleCarrier, bareCarrier, ordinaryBlank, formattedCarrier })
            {
                TestAssert.Equal(2, pages.Length);
                TestAssert.Contains(oldFooter, Text(pages[0]));
                TestAssert.DoesNotContain(newFooter, Text(pages[0]));
                TestAssert.Contains(newFooter, Text(pages[1]));
                TestAssert.DoesNotContain(oldFooter, Text(pages[1]));
                TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(pages[0], outgoingLabel)
                    .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(visibleCarrier[0], outgoingLabel)),
                    "The outgoing label keeps its painted position.");
                TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(pages[0], oldFooter)
                    .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(visibleCarrier[0], oldFooter)),
                    "The shared physical page keeps its outgoing footer geometry.");
                foreach (string label in new[] { laterLabel, newFooter })
                    TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(pages[1], label)
                        .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(visibleCarrier[1], label)),
                        "Later body and footer ink keep their incoming page positions.");
            }

            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(bareCarrier[0], incomingLabel)
                .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(visibleCarrier[0], incomingLabel)),
                "A bare section carrier has the same incoming text geometry as the boundary on the preceding visible line.");
            TestAssert.Equal(linePitch, Gap(bareCarrier[0]));
            TestAssert.Equal(2d * linePitch, Gap(ordinaryBlank[0]));
            TestAssert.True(Gap(formattedCarrier[0]) > 2d * linePitch,
                "The explicit before-spacing keeps an occupied carrier slot in this single-column transition.");

            PdfPage[] Paint(bool separateCarrier = false, bool addOrdinaryBlank = false, bool explicitBefore = false)
            {
                PdfPage[] pages = [];
                WithMutation("two-default", (parts, xml) =>
                {
                    parts["word/styles.xml"] = Encoding.UTF8.GetBytes($"""
                        <w:styles xmlns:w="{W}"><w:docDefaults><w:pPrDefault><w:pPr>
                          <w:spacing w:before="0" w:after="0" w:line="260" w:lineRule="exact"/>
                        </w:pPr></w:pPrDefault></w:docDefaults></w:styles>
                        """);
                    XElement body = xml.Root!.Element(W + "body")!;
                    XElement outgoing = new(body.Descendants(W + "sectPr").First());
                    XElement incoming = new(body.Element(W + "sectPr")!);
                    outgoing.Elements(W + "headerReference").Remove();
                    incoming.Elements(W + "headerReference").Remove();
                    incoming.Element(W + "type")!.SetAttributeValue(W + "val", "continuous");
                    AddFooter(parts, outgoing, "default", oldFooter);
                    const string footerId = "incoming-footer";
                    incoming.AddFirst(new XElement(W + "footerReference", new XAttribute(W + "type", "default"), new XAttribute(R + "id", footerId)));
                    AddStoryPart(parts, footerId, "footer", new XElement(W + "ftr", Paragraph(newFooter)));

                    XElement previous = Paragraph(outgoingLabel);
                    XElement tail = Paragraph(laterLabel);
                    tail.AddFirst(new XElement(W + "pPr", new XElement(W + "pageBreakBefore")));
                    var boundary = new XElement(W + "pPr", outgoing);
                    if (explicitBefore)
                        boundary.AddFirst(new XElement(W + "spacing", new XAttribute(W + "before", 120),
                            new XAttribute(W + "after", 0), new XAttribute(W + "line", 260), new XAttribute(W + "lineRule", "exact")));
                    XElement? carrier = null;
                    if (separateCarrier) carrier = new XElement(W + "p", boundary);
                    else previous.AddFirst(boundary);
                    body.ReplaceNodes(previous, carrier, addOrdinaryBlank ? new XElement(W + "p") : null,
                        Paragraph(incomingLabel), tail, incoming);
                }, path => pages = Render(path, mode, renderer));
                return pages;
            }
        }

        static double Gap(PdfPage page) => Math.Round(
            PortableRenderingTests.ReadPaintedSourceLabel(page, outgoingLabel)[0].Origin.Y -
            PortableRenderingTests.ReadPaintedSourceLabel(page, incomingLabel)[0].Origin.Y, 3);
    }

    public static void DocxFixedParagraphFrameKeepsItsContinuousSectionCarrierAndFollower()
    {
        const string subject = "Subject", greeting = "Greeting marker", following = "Body marker";
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in Modes)
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(fonts, mode, geometry);
            PdfPage ordinary = Paint(width: null);
            PdfPage framed = Paint(width: 9100);
            PdfPage lower = Paint(width: 9100, offset: 600);
            TestAssert.Equal(Baseline(ordinary, subject), Baseline(framed, subject));
            TestAssert.Equal(20d, Gap(ordinary, greeting, framed, greeting));
            TestAssert.Equal(20d, Gap(framed, greeting, framed, following));
            TestAssert.Equal(framed.Content, Render(width: 9100, stored: true).Single().Content);
            TestAssert.Equal(10d, Gap(framed, greeting, lower, greeting));
            TestAssert.Equal(10d, Gap(framed, following, lower, following));
            TestAssert.Equal(ordinary.Content, Paint(width: 4000).Content);
            TestAssert.Equal(ordinary.Content, Paint(width: 9100, height: 100).Content);
            TestAssert.Equal(ordinary.Content, Paint(width: 9100, offset: 15400).Content);

            PdfPage[] shortOrdinary = Render(width: null, pageHeight: 5400, followerRepeats: 9);
            PdfPage[] shortFramed = Render(width: 9100, pageHeight: 5400, followerRepeats: 9);
            TestAssert.True(shortOrdinary.Select(page => page.Content).SequenceEqual(shortFramed.Select(page => page.Content)),
                "A follower that needs more room retains ordinary page admission.");
            var shortStored = Render(width: 9100, pageHeight: 5400, followerRepeats: 9, stored: true);
            TestAssert.True(shortOrdinary.Select(page => page.Content).SequenceEqual(shortStored.Select(page => page.Content)),
                "Storing the frame keeps the same follower admission.");

            PdfPage Paint(int? width, int height = 400, int offset = 400) => Render(width, height, offset).Single();

            PdfPage[] Render(int? width, int height = 400, int offset = 400, int pageHeight = 16000, int followerRepeats = 1,
                bool stored = false)
            {
                XElement Section(bool incoming) => new(W + "sectPr",
                    incoming ? new XElement(W + "type", new XAttribute(W + "val", "continuous")) : null,
                    new XElement(W + "pgSz", new XAttribute(W + "w", 12000), new XAttribute(W + "h", pageHeight)),
                    new XElement(W + "pgMar", new XAttribute(W + "top", 1440), new XAttribute(W + "bottom", 1440),
                        new XAttribute(W + "left", 1440), new XAttribute(W + "right", 1440)));

                XElement TextParagraph(string text, params XElement[] properties) => new(W + "p",
                    new XElement(W + "pPr", properties,
                        new XElement(W + "spacing", new XAttribute(W + "before", 0), new XAttribute(W + "after", 0),
                            new XAttribute(W + "line", 360), new XAttribute(W + "lineRule", "auto"))),
                    new XElement(W + "r", new XElement(W + "rPr", new XElement(W + "sz", new XAttribute(W + "val", 28))),
                        new XElement(W + "t", text)));

                var table = new XElement(W + "tbl", new XElement(W + "tblPr"),
                    new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", 8000))),
                    new XElement(W + "tr", new XElement(W + "tc", TextParagraph(subject))));
                var carrier = TextParagraph(greeting, Section(incoming: false));
                if (width is int frameWidth)
                    carrier.Element(W + "pPr")!.AddFirst(new XElement(W + "framePr",
                        new XAttribute(W + "w", frameWidth), new XAttribute(W + "h", height), new XAttribute(W + "hRule", "exact"),
                        new XAttribute(W + "wrap", "auto"), new XAttribute(W + "hAnchor", "page"), new XAttribute(W + "vAnchor", "text"),
                        new XAttribute(W + "x", 1440), new XAttribute(W + "y", offset)));

                using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/document.xml"] = new XElement(W + "document", new XElement(W + "body",
                        TextParagraph("Above subject"), table,
                        stored ? new XElement(W + "customXml", new XAttribute(W + "element", "carrier"), carrier) : carrier,
                        TextParagraph(string.Join(' ', Enumerable.Repeat(following, followerRepeats))), Section(incoming: true))).ToString()
                });
                return renderer.RenderPagesAsync(DocxTests.ReadDocx(input, mode), null, default).ToBlockingEnumerable().ToArray();
            }
        }

        static double Baseline(PdfPage page, string label) =>
            PortableRenderingTests.ReadPaintedSourceLabel(page, label)[0].Origin.Y;

        static double Gap(PdfPage first, string firstLabel, PdfPage second, string secondLabel) =>
            Math.Round(Baseline(first, firstLabel) - Baseline(second, secondLabel), 3);
    }

    public static void DocxContinuousSectionKeepsInheritedStaticStoriesOnOnePage()
    {
        foreach (var mode in Modes)
        {
            PdfPage continuous = RenderSection("continuous", mode).Single();
            PdfPage plain = RenderSection("continuous", mode, mergeSections: true).Single();
            TestAssert.Equal(plain.Content, continuous.Content);
            string text = Text(continuous);
            TestAssert.Contains("SECTION ONE", text);
            TestAssert.Contains("SECTION TWO", text);
            TestAssert.Equal(1, text.Split("FIRST SECTION DEFAULT", StringSplitOptions.None).Length - 1);
            TestAssert.Equal(1, text.Split("PUBLIC SHARED FOOTER", StringSplitOptions.None).Length - 1);
            TestAssert.Equal(0, continuous.Annotations.Single().Destination!.Value.PageIndex);
            TestAssert.True(plain.Annotations.SequenceEqual(continuous.Annotations),
                "A continuous boundary with the same static stories preserves the link and its physical destination.");

            PdfPage[] separate = RenderSection("nextPage", mode);
            TestAssert.Equal(2, separate.Length);
            TestAssert.Contains("SECTION TWO", Text(separate[1]));
            TestAssert.Equal(1, separate[0].Annotations.Single().Destination!.Value.PageIndex);
        }

        static PdfPage[] RenderSection(string startType, OoxPdfDocxMarkupMode mode, bool mergeSections = false)
        {
            PdfPage[] pages = [];
            WithMutation("two-default", (parts, xml) =>
            {
                XElement body = xml.Root!.Element(W + "body")!;
                XElement[] paragraphs = body.Elements(W + "p").ToArray();
                XElement firstProperties = paragraphs[0].Element(W + "pPr")!;
                XElement outgoing = firstProperties.Element(W + "sectPr")!;
                XElement incoming = body.Element(W + "sectPr")!;
                firstProperties.AddFirst(new XElement(W + "spacing", new XAttribute(W + "after", 0)));
                incoming.Elements(W + "headerReference").Remove();
                incoming.Element(W + "type")!.SetAttributeValue(W + "val", startType);
                LinkToSection(paragraphs[0], paragraphs[1], "ContinuousBodyTarget");
                AddFooter(parts, mergeSections ? incoming : outgoing, "default", "PUBLIC SHARED FOOTER");
                if (mergeSections)
                {
                    incoming.AddFirst(new XElement(outgoing.Element(W + "headerReference")!));
                    outgoing.Remove();
                }
            }, path => pages = Render(path, mode));
            return pages;
        }
    }

    public static void DocxSharedContinuousPageKeepsFirstSectionStoriesWithAbsoluteCellBox()
    {
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        string fixture = TestFixtures.PublicCasePath("TableGridOrigins/Containers/floating-table-ordered.docx");
        using var archive = ZipFile.OpenRead(fixture);
        using var xmlStream = archive.GetEntry("word/document.xml")!.Open();
        XElement drawingRun = XDocument.Load(xmlStream).Descendants(wp + "anchor").Single().Ancestors(W + "r").First();

        foreach (var mode in Modes)
        foreach (var (type, start, wrap, sharesPage) in new[]
        {
            ("continuous", 1, "wrapNone", true),
            ("continuous", 2, "wrapNone", false),
            ("continuous", 1, "wrapSquare", false),
            ("nextPage", 1, "wrapNone", false)
        })
        WithMutation("two-default", (parts, xml) =>
        {
            XElement body = xml.Root!.Element(W + "body")!;
            XElement[] paragraphs = body.Elements(W + "p").ToArray();
            XElement outgoing = paragraphs[0].Element(W + "pPr")!.Element(W + "sectPr")!;
            XElement incoming = body.Element(W + "sectPr")!;
            outgoing.Add(new XElement(W + "titlePg"));
            outgoing.AddFirst(new XElement(W + "headerReference", new XAttribute(W + "type", "first"),
                new XAttribute(R + "id", "physical-first")));
            AddStoryPart(parts, "physical-first", "header", new XElement(W + "hdr", Paragraph("OUTGOING TITLE HEADER")));
            AddFooter(parts, outgoing, "first", "OUTGOING TITLE FOOTER");
            AddFooter(parts, incoming, "default", "INCOMING BODY FOOTER");
            incoming.Element(W + "type")!.SetAttributeValue(W + "val", type);
            incoming.Element(W + "pgMar")!.SetAttributeValue(W + "footer", 430);
            incoming.Add(new XElement(W + "pgNumType", new XAttribute(W + "start", start)));

            var run = new XElement(drawingRun);
            var anchor = run.Descendants(wp + "anchor").Single();
            anchor.SetAttributeValue("layoutInCell", "0");
            SetAxis("positionH", 340);
            SetAxis("positionV", 150);
            anchor.Elements().Single(e => e.Name.Namespace == wp && e.Name.LocalName.StartsWith("wrap", StringComparison.Ordinal))
                .ReplaceWith(new XElement(wp + wrap, wrap == "wrapSquare" ? new XAttribute("wrapText", "bothSides") : null));
            anchor.Descendants(W + "txbxContent").Single().ReplaceNodes(Paragraph("ABSOLUTE CELL BOX"));
            var owner = Paragraph("ABSOLUTE CELL OWNER");
            owner.Add(run);
            incoming.AddBeforeSelf(new XElement(W + "tbl",
                new XElement(W + "tblPr", new XElement(W + "tblLayout", new XAttribute(W + "type", "fixed"))),
                new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", 3000))),
                new XElement(W + "tr", new XElement(W + "tc", owner))),
                Break(), Paragraph("NATURAL INCOMING STORY"));

            void SetAxis(string name, int points)
            {
                XElement axis = anchor.Element(wp + name)!;
                axis.SetAttributeValue("relativeFrom", "page");
                axis.ReplaceNodes(new XElement(wp + "posOffset", points * 12700));
            }
        }, path =>
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                    : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var pages = Render(path, mode, renderer);
            TestAssert.Equal(sharesPage ? 2 : 3, pages.Length);
            string first = Text(pages[0]);
            string ownerPage = Text(pages[sharesPage ? 0 : 1]);
            TestAssert.Contains("SECTION ONE", first);
            TestAssert.Contains("OUTGOING TITLE HEADER", first);
            TestAssert.Contains("OUTGOING TITLE FOOTER", first);
            TestAssert.DoesNotContain("SECOND SECTION DEFAULT", first);
            TestAssert.DoesNotContain("INCOMING BODY FOOTER", first);
            TestAssert.Contains("SECTION TWO", ownerPage);
            TestAssert.Contains("ABSOLUTE CELL OWNER", ownerPage);
            DocxInlineCompositionTests.AssertSourceLabelsPaint(pages[sharesPage ? 0 : 1], mode,
                ["ABSOLUTE CELL BOX"], "absolute continuous body cell");
            TestAssert.Contains("NATURAL INCOMING STORY", Text(pages[^1]));
            TestAssert.Contains("SECOND SECTION DEFAULT", Text(pages[^1]));
            TestAssert.Contains("INCOMING BODY FOOTER", Text(pages[^1]));
        });
    }

    public static void DocxSectionNavigationSelectsFirstThenDefaultAndEvenStories()
    {
        foreach (var mode in Modes)
        WithMutation("two-title", (parts, xml) => {
            XElement body = xml.Root!.Element(W+"body")!;
            XElement final = body.Element(W+"sectPr")!;
            final.AddBeforeSelf(Break(), Paragraph("CONTINUATION"), Break(), Paragraph("EVEN CONTINUATION"));
            AddFooter(parts, final, "default", "FOOTER DEFAULT");
            AddFooter(parts, final, "first", "FOOTER FIRST");
            var settings = XDocument.Parse(Encoding.UTF8.GetString(parts["word/settings.xml"]));
            settings.Root!.Elements(W+"evenAndOddHeaders").Remove();
            settings.Root.Add(new XElement(W+"evenAndOddHeaders"));
            parts["word/settings.xml"] = Encoding.UTF8.GetBytes(settings.ToString());
        }, path => {
            var document = DocxTests.ReadDocx(path, mode);
            var renderer = Renderer(mode);
            PdfPage[] pages = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(4, pages.Length);
            TestAssert.Contains("SECOND SECTION FIRST", Text(pages[1]));
            TestAssert.Contains("FOOTER FIRST", Text(pages[1]));
            TestAssert.Contains("SECOND SECTION DEFAULT", Text(pages[2]));
            TestAssert.Contains("FOOTER DEFAULT", Text(pages[2]));
            TestAssert.True(!Text(pages[3]).Contains("SECOND SECTION") && !Text(pages[3]).Contains("FOOTER"),
                "An undefined even variant remains empty; the first variant applies only at the owning section's first page.");
        });
    }

    public static void DocxContinuousSectionKeepsTheIncomingTitlePage()
    {
        foreach (var mode in Modes)
        foreach (string start in new[] { "shared", "after-break", "break-before" })
        WithMutation("two-title", (parts, xml) =>
        {
            XElement body = xml.Root!.Element(W + "body")!;
            XElement[] paragraphs = body.Elements(W + "p").ToArray();
            XElement outgoing = paragraphs[0].Element(W + "pPr")!.Element(W + "sectPr")!;
            XElement incoming = body.Element(W + "sectPr")!;
            incoming.Element(W + "type")!.SetAttributeValue(W + "val", "continuous");
            AddFooter(parts, incoming, "default", "CONTINUOUS DEFAULT FOOTER");
            AddFooter(parts, incoming, "first", "CONTINUOUS TITLE FOOTER");
            if (start == "after-break")
            {
                outgoing.Remove();
                paragraphs[0].AddAfterSelf(Break(), new XElement(W + "p", new XElement(W + "pPr", outgoing)));
            }
            if (start == "break-before")
                paragraphs[1].AddFirst(new XElement(W + "pPr", new XElement(W + "pageBreakBefore")));
            incoming.AddBeforeSelf(new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "pageBreakBefore")),
                new XElement(W + "r", new XElement(W + "t", "SECTION TWO CONTINUATION"))));
        }, path =>
        {
            PdfPage[] pages = Render(path, mode);
            bool sharesPage = start == "shared";
            TestAssert.Equal(sharesPage ? 2 : 3, pages.Length);
            TestAssert.Contains("SECTION ONE", Text(pages[0]));
            TestAssert.Contains("FIRST SECTION DEFAULT", Text(pages[0]));
            string startPage = Text(pages[sharesPage ? 0 : 1]);
            TestAssert.Contains("SECTION TWO", startPage);
            TestAssert.DoesNotContain("SECOND SECTION DEFAULT", startPage);
            if (sharesPage)
            {
                TestAssert.DoesNotContain("SECOND SECTION FIRST", string.Concat(pages.Select(Text)));
                TestAssert.DoesNotContain("CONTINUOUS TITLE FOOTER", string.Concat(pages.Select(Text)));
            }
            else
            {
                TestAssert.Contains("SECOND SECTION FIRST", startPage);
                TestAssert.Contains("CONTINUOUS TITLE FOOTER", startPage);
            }
            TestAssert.Contains("SECTION TWO CONTINUATION", Text(pages[^1]));
            TestAssert.Contains("SECOND SECTION DEFAULT", Text(pages[^1]));
            TestAssert.Contains("CONTINUOUS DEFAULT FOOTER", Text(pages[^1]));
        });
    }

    public static void DocxStaticSectionTotalKeepsItsSlotBetweenPageFields()
    {
        foreach (var mode in Modes)
        foreach (bool twoColumns in new[] { false, true })
        foreach (var (instruction, expected) in new[]
        {
            ("SECTIONPAGES \\* Arabic \\* MERGEFORMAT", 2),
            ("SECTIONPAGES \\* Roman \\* MERGEFORMAT", 7),
        })
        WithMutation("two-title", (parts, xml) =>
        {
            XElement body = xml.Root!.Element(W + "body")!;
            XElement incoming = body.Element(W + "sectPr")!;
            incoming.Elements(W + "footerReference").Remove();
            incoming.Elements(W + "titlePg").Remove();
            incoming.Elements(W + "pgNumType").Remove();
            incoming.Elements(W + "cols").Remove();
            if (twoColumns) incoming.Add(new XElement(W + "cols", new XAttribute(W + "num", 2)));
            incoming.AddFirst(new XElement(W + "footerReference", new XAttribute(W + "type", "default"),
                new XAttribute(R + "id", "combined-section-total")));
            incoming.AddBeforeSelf(new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "pageBreakBefore")),
                Run("LAST SHEET")));
            AddStoryPart(parts, "combined-section-total", "footer", new XElement(W + "ftr", new XElement(W + "p",
                Run("Page "), Field("PAGE"), Run(" of "), Field(instruction), Run(" ("), Field("NUMPAGES"), Run(" in total)"))));
        }, path =>
        {
            PdfPage[] pages = Render(path, mode);
            TestAssert.Equal(3, pages.Length);
            TestAssert.Contains($"Page 2 of {expected} (3 in total)", Text(pages[1]));
            TestAssert.Contains($"Page 3 of {expected} (3 in total)", Text(pages[2]));
        });

        static XElement Run(string text) => new(W + "r", new XElement(W + "t",
            new XAttribute(XNamespace.Xml + "space", "preserve"), text));

        static XElement[] Field(string instruction) =>
        [
            Marker("begin"),
            new(W + "r", new XElement(W + "instrText", new XAttribute(XNamespace.Xml + "space", "preserve"), instruction)),
            Marker("separate"), Run("7"), Marker("end"),
        ];

        static XElement Marker(string type) => new(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", type)));
    }

    public static void DocxBodySectionTotalFollowsItsSourceOnASharedSheet()
    {
        foreach (var mode in Modes)
        foreach (bool locked in new[] { false, true })
        WithMutation("two-default", (parts, xml) =>
        {
            XElement body = xml.Root!.Element(W + "body")!;
            XElement[] paragraphs = body.Elements(W + "p").ToArray();
            XElement firstProperties = paragraphs[0].Element(W + "pPr")!;
            XElement outgoing = firstProperties.Element(W + "sectPr")!;
            XElement incoming = body.Element(W + "sectPr")!;
            incoming.Element(W + "type")!.SetAttributeValue(W + "val", "continuous");
            incoming.Elements(W + "headerReference").Remove();
            AddFooter(parts, outgoing, "default", "OUTGOING FOOTER ", appendPage: true, lockSectionCount: false);
            firstProperties.AddFirst(new XElement(W + "pageBreakBefore"));
            paragraphs[0].AddBeforeSelf(new XElement(W + "p", Run("OPENING SHEET")));
            paragraphs[0].Elements(W + "r").Remove();
            paragraphs[0].Add(Run("OLD TOTAL "), Field(locked), Run(" LITERAL 7"));
            paragraphs[1].Elements(W + "r").Remove();
            paragraphs[1].Add(Run("NEW TOTAL "), Field(locked), Run(" LITERAL 7"));
            for (int i = 3; i <= 4; i++)
                incoming.AddBeforeSelf(new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "pageBreakBefore")),
                    Run($"CONTINUATION {i}")));
        }, path =>
        {
            PdfPage[] pages = Render(path, mode);
            TestAssert.Equal(4, pages.Length);
            TestAssert.Contains("OPENING SHEET", Text(pages[0]));
            string shared = Text(pages[1]);
            TestAssert.Contains($"OLD TOTAL {(locked ? 7 : 2)} LITERAL 7", shared);
            TestAssert.Contains($"NEW TOTAL {(locked ? 7 : 3)} LITERAL 7", shared);
            TestAssert.Contains("OUTGOING FOOTER 2 OF 2", shared);
            TestAssert.Contains("OUTGOING FOOTER 3 OF 3", Text(pages[2]));
            TestAssert.Contains("CONTINUATION 4", Text(pages[3]));
        });

        static XElement Run(string text) => new(W + "r",
            new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text));

        static XElement[] Field(bool locked) =>
        [
            Marker("begin", locked ? new XAttribute(W + "fldLock", "true") : null),
            new(W + "r", new XElement(W + "instrText", new XAttribute(XNamespace.Xml + "space", "preserve"), " SECTIONPAGES ")),
            Marker("separate"), Run("7"), Marker("end"),
        ];

        static XElement Marker(string type, XAttribute? locked = null) =>
            new(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", type), locked));
    }

    public static void DocxContinuousSectionRestartsWhenItsFirstPositionedTableMoves()
    {
        foreach (var mode in Modes)
        foreach (var (firstRowStays, hasLongRow) in new[] { (false, true), (true, false), (true, true) })
        foreach (bool lockSectionCount in new[] { false, true })
        WithMutation("two-title", (parts, xml) =>
        {
            XElement body = xml.Root!.Element(W + "body")!;
            XElement[] paragraphs = body.Elements(W + "p").ToArray();
            XElement outgoing = paragraphs[0].Element(W + "pPr")!.Element(W + "sectPr")!;
            XElement incoming = body.Element(W + "sectPr")!;
            incoming.Element(W + "type")!.SetAttributeValue(W + "val", "continuous");
            incoming.Element(W + "pgMar")!.AddAfterSelf(new XElement(W + "pgNumType", new XAttribute(W + "start", 1)));
            AddFooter(parts, incoming, "default", "CONTINUOUS DEFAULT ", appendPage: true, lockSectionCount: lockSectionCount);
            AddFooter(parts, incoming, "first", "CONTINUOUS FIRST ", appendPage: true, lockSectionCount: lockSectionCount);

            for (int i = 1; i <= 51; i++)
                paragraphs[0].AddBeforeSelf(ExactParagraph($"OUTGOING {i:00}"));
            paragraphs[0].ReplaceWith(new XElement(W + "p", new XElement(W + "pPr", Spacing(), new XElement(outgoing))));
            paragraphs[1].ReplaceWith(
                new XElement(W + "tbl",
                    new XElement(W + "tblPr", new XElement(W + "tblpPr",
                        new XAttribute(W + "vertAnchor", "text"), new XAttribute(W + "tblpY", 1))),
                    new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", 9000))),
                    firstRowStays ? Row("FIRST INCOMING ROW", 400) : null,
                    hasLongRow ? Row("TALL INCOMING ROW", 2000) : null),
                ExactParagraph("AFTER TABLE", pageBreak: !hasLongRow),
                ExactParagraph("INCOMING CONTINUATION", pageBreak: true));
        }, path =>
        {
            PdfPage[] pages = Render(path, mode);
            TestAssert.Equal(3, pages.Length);
            string first = Text(pages[0]), second = Text(pages[1]), third = Text(pages[2]);
            TestAssert.Contains("OUTGOING 51", first);
            TestAssert.DoesNotContain("CONTINUOUS FIRST", first);
            TestAssert.DoesNotContain("CONTINUOUS DEFAULT", first);
            TestAssert.DoesNotContain("TALL INCOMING ROW", first);
            if (firstRowStays) TestAssert.Contains("FIRST INCOMING ROW", first);
            if (hasLongRow) TestAssert.Contains("TALL INCOMING ROW", second);
            TestAssert.Contains("AFTER TABLE", second);
            TestAssert.Contains("INCOMING CONTINUATION", third);
            int sectionCount = lockSectionCount ? 7 : firstRowStays ? 3 : 2;
            TestAssert.Contains(firstRowStays ? $"CONTINUOUS DEFAULT 2 OF {sectionCount}" : $"CONTINUOUS FIRST 1 OF {sectionCount}", second);
            TestAssert.Contains(firstRowStays ? $"CONTINUOUS DEFAULT 3 OF {sectionCount}" : $"CONTINUOUS DEFAULT 2 OF {sectionCount}", third);

            if (firstRowStays && !hasLongRow && !lockSectionCount)
            {
                var sparseFace = PdfEmbeddedFont.Create(TestFontBuilder.LoadTestFont(),
                    TestFontBuilder.AllCodePoints().Where(codePoint => codePoint != '3').ToArray(), CancellationToken.None);
                byte[] sparseBytes = sparseFace.FontProgramBytes.ToArray();
                var sparseFont = OpenTypeFont.Load(sparseBytes);
                TestAssert.Equal((ushort)0, sparseFont.MapCodePoint('3'));
                TestAssert.Equal(sparseFont.GetAdvanceWidth(0), sparseFont.GetAdvanceWidth(sparseFont.MapCodePoint('7')));
                var resolver = new FontTests.FamilyFontResolver(new Dictionary<string, byte[]> { ["Sparse"] = sparseBytes }, "Sparse");
                var renderer = new DocxRenderer(resolver, mode, mode == OoxPdfDocxMarkupMode.Final
                    ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
                var sparsePages = Render(path, mode, renderer);
                TestAssert.Equal(3, sparsePages.Length);
                TestAssert.Contains("CONTINUOUS DEFAULT 2 OF 7", Text(sparsePages[1]));
            }
        });

        static XElement Spacing() => new(W + "spacing",
            new XAttribute(W + "before", 0), new XAttribute(W + "after", 0),
            new XAttribute(W + "line", 240), new XAttribute(W + "lineRule", "exact"));

        static XElement ExactParagraph(string text, bool pageBreak = false) => new(W + "p",
            new XElement(W + "pPr", pageBreak ? new XElement(W + "pageBreakBefore") : null, Spacing()),
            new XElement(W + "r", new XElement(W + "t", text)));

        static XElement Row(string text, int height) => new(W + "tr",
            new XElement(W + "trPr", new XElement(W + "trHeight", new XAttribute(W + "val", height))),
            new XElement(W + "tc", new XElement(W + "tcPr",
                new XElement(W + "tcW", new XAttribute(W + "type", "dxa"), new XAttribute(W + "w", 9000))),
                ExactParagraph(text)));
    }

    public static void DocxContinuousSectionRestartsWhenItsFirstInlinePictureMoves()
    {
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in Modes)
        foreach (bool moves in new[] { true, false })
        {
            int outgoingLineCount = moves ? 51 : 40;
            WithMutation("two-title", (parts, xml) =>
            {
                XElement body = xml.Root!.Element(W + "body")!;
                XElement[] paragraphs = body.Elements(W + "p").ToArray();
                XElement outgoing = paragraphs[0].Element(W + "pPr")!.Element(W + "sectPr")!;
                XElement incoming = body.Element(W + "sectPr")!;
                incoming.Element(W + "type")!.SetAttributeValue(W + "val", "continuous");
                incoming.Element(W + "pgMar")!.AddAfterSelf(new XElement(W + "pgNumType", new XAttribute(W + "start", 1)));
                AddFooter(parts, incoming, "default", "CONTINUOUS DEFAULT ", appendPage: true, lockSectionCount: false);
                AddFooter(parts, incoming, "first", "CONTINUOUS FIRST ", appendPage: true, lockSectionCount: false);

                for (int line = 1; line <= outgoingLineCount; line++)
                    paragraphs[0].AddBeforeSelf(SectionRestartParagraph($"OUTGOING {line:00}"));
                paragraphs[0].ReplaceWith(new XElement(W + "p", new XElement(W + "pPr", SectionRestartSpacing(), new XElement(outgoing))));
                paragraphs[1].ReplaceWith(new XElement(W + "p", CreateSectionRestartPicture(parts, 100)), SectionRestartParagraph("AFTER PICTURE"),
                    SectionRestartParagraph("INCOMING CONTINUATION", pageBreak: true));
            }, path =>
            {
                var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                    : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
                var pages = Render(path, mode, new DocxRenderer(fonts, mode, geometry));
                TestAssert.Equal(moves ? 3 : 2, pages.Length);
                int picturePage = moves ? 1 : 0;
                var page = pages[picturePage];
                var image = page.Images.Single();
                TestAssert.Contains("/" + image.ResourceName + " Do", page.Content);
                TestAssert.Equal(1, pages.Sum(item => item.Images.Count));
                TestAssert.Contains("AFTER PICTURE", Text(page));
                TestAssert.Contains($"OUTGOING {outgoingLineCount:00}", Text(pages[0]));
                TestAssert.Contains("FIRST SECTION DEFAULT", Text(pages[0]));
                TestAssert.DoesNotContain("CONTINUOUS FIRST", Text(pages[0]));
                TestAssert.DoesNotContain("CONTINUOUS DEFAULT", Text(pages[0]));
                if (moves)
                    TestAssert.Contains("CONTINUOUS FIRST 1 OF 2", Text(page));
                TestAssert.Contains("INCOMING CONTINUATION", Text(pages[^1]));
                TestAssert.Contains("CONTINUOUS DEFAULT 2 OF 2", Text(pages[^1]));
                TestAssert.DoesNotContain("CONTINUOUS FIRST", Text(pages[^1]));
            });
        }
    }

    public static void DocxContinuousColumnPrefixKeepsTheOutgoingFooterBeforeKeptContent()
    {
        const string prefixLabel = "FITTING PREFIX", keptLabel = "KEPT LINE 1";
        const string firstFooter = "INCOMING FIRST", defaultFooter = "INCOMING DEFAULT";
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in Modes)
        {
            var fitting = RenderPrefix(mode, 12);
            TestAssert.Equal(2, fitting.Length);
            TestAssert.Contains("FIRST SECTION DEFAULT", Text(fitting[0]));
            TestAssert.DoesNotContain("INCOMING", Text(fitting[0]));
            TestAssert.DoesNotContain(keptLabel, Text(fitting[0]));
            TestAssert.Contains(defaultFooter, Text(fitting[1]));
            TestAssert.DoesNotContain(firstFooter, Text(fitting[1]));
            var last = PortableRenderingTests.ReadPaintedSourceLabel(fitting[0], "OUTGOING 16")[0].Origin;
            var prefix = PortableRenderingTests.ReadPaintedSourceLabel(fitting[0], prefixLabel)[0].Origin;
            var kept = PortableRenderingTests.ReadPaintedSourceLabel(fitting[1], keptLabel)[0].Origin;
            TestAssert.Equal(last.X, prefix.X);
            TestAssert.Equal(last.X, kept.X);
            TestAssert.Equal(12d, Math.Round(last.Y - prefix.Y, 3));
            TestAssert.Contains("KEPT LINE 6", Text(fitting[1]));
            TestAssert.Contains("AFTER KEPT", Text(fitting[1]));

            var tooTall = RenderPrefix(mode, 42);
            TestAssert.Contains("FIRST SECTION DEFAULT", Text(tooTall[0]));
            TestAssert.DoesNotContain(prefixLabel, Text(tooTall[0]));
            TestAssert.Contains(firstFooter, Text(tooTall[1]));
            PortableRenderingTests.ReadPaintedSourceLabel(tooTall[1], prefixLabel);
        }

        PdfPage[] RenderPrefix(OoxPdfDocxMarkupMode mode, int prefixHeight)
        {
            PdfPage[] pages = [];
            WithMutation("two-title", (parts, xml) =>
            {
                XElement body = xml.Root!.Element(W + "body")!;
                XElement outgoing = body.Elements(W + "p").First().Element(W + "pPr")!.Element(W + "sectPr")!;
                XElement incoming = body.Element(W + "sectPr")!;
                foreach (var section in new[] { outgoing, incoming })
                {
                    section.Element(W + "pgSz")!.ReplaceAttributes(new XAttribute(W + "w", 12240), new XAttribute(W + "h", 6000));
                    section.Element(W + "pgMar")!.ReplaceAttributes(new[] { "top", "bottom", "left", "right", "header", "footer" }
                        .Select(edge => new XAttribute(W + edge, edge is "header" or "footer" ? 360 : 720)));
                }
                outgoing.Element(W + "type")!.Remove();
                incoming.Element(W + "type")!.SetAttributeValue(W + "val", "continuous");
                incoming.SetElementValue(W + "pgNumType", null);
                incoming.Add(new XElement(W + "pgNumType", new XAttribute(W + "start", 1)));
                incoming.SetElementValue(W + "cols", null);
                incoming.Add(new XElement(W + "cols", new XAttribute(W + "num", 2), new XAttribute(W + "space", 720)));
                incoming.Elements(W + "footerReference").Remove();
                AddFooter(parts, incoming, "default", defaultFooter);
                AddFooter(parts, incoming, "first", firstFooter);

                var prefix = SectionRestartParagraph(prefixLabel);
                prefix.Element(W + "pPr")!.Element(W + "spacing")!.SetAttributeValue(W + "line", prefixHeight * 20);
                var kept = new XElement(W + "p",
                    new XElement(W + "pPr", new XElement(W + "keepLines"), SectionRestartSpacing()),
                    new XElement(W + "r", new XElement(W + "br", new XAttribute(W + "type", "column")),
                        Enumerable.Range(1, 6).SelectMany(line => line == 1
                            ? new[] { new XElement(W + "t", keptLabel) }
                            : new[] { new XElement(W + "br"), new XElement(W + "t", $"KEPT LINE {line}") })));
                body.ReplaceNodes(Enumerable.Range(1, 16).Select(line => SectionRestartParagraph($"OUTGOING {line}")),
                    new XElement(W + "p", new XElement(W + "pPr", SectionRestartSpacing(), new XElement(outgoing))),
                    prefix, kept, SectionRestartParagraph("AFTER KEPT"), incoming);
            }, path => pages = Render(path, mode, new DocxRenderer(fonts, mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)));
            return pages;
        }
    }

    public static void DocxContinuousSectionRestartsWhenItsFirstSquareAnchorOwnsAFreshPage()
    {
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        string fixture = TestFixtures.PublicCasePath("TableGridOrigins/Containers/floating-table-ordered.docx");
        using var archive = ZipFile.OpenRead(fixture);
        using var xmlStream = archive.GetEntry("word/document.xml")!.Open();
        XElement sourceRun = XDocument.Load(xmlStream).Descendants(wp + "anchor").Single().Ancestors(W + "r").First();
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in Modes)
        foreach (bool textBox in new[] { false, true })
        WithMutation("two-title", (parts, xml) =>
        {
            XElement body = xml.Root!.Element(W + "body")!;
            XElement[] paragraphs = body.Elements(W + "p").ToArray();
            XElement outgoing = paragraphs[0].Element(W + "pPr")!.Element(W + "sectPr")!;
            XElement incoming = body.Element(W + "sectPr")!;
            foreach (XElement section in new[] { outgoing, incoming })
            {
                section.Element(W + "pgSz")!.ReplaceAttributes(new XAttribute(W + "w", 11906), new XAttribute(W + "h", 16838));
                section.Element(W + "pgMar")!.ReplaceAttributes(new XAttribute(W + "top", 1417),
                    new XAttribute(W + "bottom", 1134), new XAttribute(W + "left", 1417), new XAttribute(W + "right", 1417),
                    new XAttribute(W + "header", 708), new XAttribute(W + "footer", 708));
            }
            outgoing.Element(W + "type")!.Remove();
            incoming.Element(W + "type")!.SetAttributeValue(W + "val", "continuous");
            incoming.Element(W + "pgMar")!.AddAfterSelf(new XElement(W + "pgNumType", new XAttribute(W + "start", 1)));
            AddFooter(parts, incoming, "default", "CONTINUOUS DEFAULT ", appendPage: true, lockSectionCount: false);
            AddFooter(parts, incoming, "first", "CONTINUOUS FIRST ", appendPage: true, lockSectionCount: false);

            var run = new XElement(sourceRun);
            var anchor = run.Descendants(wp + "anchor").Single();
            var horizontal = anchor.Element(wp + "positionH")!;
            horizontal.SetAttributeValue("relativeFrom", "column");
            horizontal.Element(wp + "posOffset")!.SetValue(3600000);
            anchor.Element(wp + "wrapNone")!.ReplaceWith(new XElement(wp + "wrapSquare", new XAttribute("wrapText", "bothSides")));
            var extent = anchor.Element(wp + "extent")!;
            extent.SetAttributeValue("cx", 30 * 12700);
            extent.SetAttributeValue("cy", 30 * 12700);
            if (textBox)
            {
                var shapeExtent = anchor.Descendants(a + "ext").Single();
                shapeExtent.ReplaceAttributes(extent.Attributes());
                // Keep the 30pt frame and its default insets. At 7pt, the
                // portable face fits the donor's label on one line.
                var boxLabel = SectionRestartParagraph("Box");
                boxLabel.Element(W + "r")!.AddFirst(new XElement(W + "rPr",
                    new XElement(W + "sz", new XAttribute(W + "val", 14))));
                anchor.Descendants(W + "txbxContent").Single().ReplaceNodes(boxLabel);
            }
            else
            {
                anchor.Element(a + "graphic")!.ReplaceWith(CreateSectionRestartPicture(parts, 30).Descendants(a + "graphic").Single());
            }

            for (int line = 1; line <= 55; line++)
                paragraphs[0].AddBeforeSelf(SectionRestartParagraph($"OUTGOING {line:00}"));
            paragraphs[0].ReplaceWith(new XElement(W + "p", new XElement(W + "pPr", SectionRestartSpacing(), new XElement(outgoing))));
            var owner = new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "keepLines"), SectionRestartSpacing()), run);
            for (int line = 1; line <= 6; line++)
            {
                owner.Add(new XElement(W + "r", new XElement(W + "t", $"ANCHOR OWNER {line:00}.")),
                    new XElement(W + "r", new XElement(W + "br")));
            }
            paragraphs[1].ReplaceWith(owner, SectionRestartParagraph("AFTER ANCHOR"),
                SectionRestartParagraph("INCOMING CONTINUATION", pageBreak: true));
        }, path =>
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var pages = Render(path, mode, new DocxRenderer(fonts, mode, geometry));
            TestAssert.Equal(3, pages.Length);
            string first = Text(pages[0]), second = Text(pages[1]), third = Text(pages[2]);
            TestAssert.Contains("FIRST SECTION DEFAULT", first);
            TestAssert.Contains("OUTGOING 55", first);
            TestAssert.DoesNotContain("ANCHOR OWNER", first);
            TestAssert.DoesNotContain("ANCHOR OWNER", third);
            TestAssert.DoesNotContain("CONTINUOUS FIRST", first);
            TestAssert.DoesNotContain("CONTINUOUS FIRST", third);
            TestAssert.DoesNotContain("CONTINUOUS DEFAULT", first);
            TestAssert.DoesNotContain("CONTINUOUS DEFAULT", second);
            for (int line = 1; line <= 6; line++)
                TestAssert.Contains($"ANCHOR OWNER {line:00}.", second);
            TestAssert.Contains("AFTER ANCHOR", second);
            TestAssert.Contains("INCOMING CONTINUATION", third);
            if (textBox)
            {
                string[] ownerLabels = Enumerable.Range(1, 6).Select(line => $"ANCHOR OWNER {line:00}.").ToArray();
                DocxInlineCompositionTests.AssertSourceLabelsPaint(pages[1], mode,
                    [.. ownerLabels, "Box", "AFTER ANCHOR"], "fresh-page section textbox");
                var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(pages[1], usePageCoordinates: true).ToArray();
                var ownerLines = ownerLabels.Select(label => shows.Single(show => show.Text.Trim() == label)).ToArray();
                var box = shows.Single(show => show.Text.Trim() == "Box");
                var after = shows.Single(show => show.Text.Trim() == "AFTER ANCHOR");
                var firstLine = ownerLines[0];
                for (int pair = 0; pair < 3; pair++)
                {
                    var left = ownerLines[2 * pair];
                    var right = ownerLines[2 * pair + 1];
                    TestAssert.True(Math.Abs(left.X - firstLine.X) < .1d && left.X < box.X && box.X < right.X &&
                        Math.Abs(left.Y - right.Y) < .1d && Math.Abs(firstLine.Y - left.Y - 12d * pair) < .1d,
                        $"Soft-break pair {pair + 1} must paint on one 12pt baseline across the box.");
                }
                TestAssert.True(Math.Abs(after.X - firstLine.X) < .1d && Math.Abs(firstLine.Y - after.Y - 48d) < .1d,
                    "The next paragraph must follow the three paired baselines and one terminal empty line.");
            }
            else
            {
                var image = pages[1].Images.Single();
                TestAssert.Contains("/" + image.ResourceName + " Do", pages[1].Content);
                TestAssert.Equal(1, pages.Sum(item => item.Images.Count));
            }
            TestAssert.Contains("CONTINUOUS FIRST 1 OF 2", second);
            TestAssert.Contains("CONTINUOUS DEFAULT 2 OF 2", third);
        });
    }

    public static void DocxContinuousColumnsRestartOnlyWhenTheOpeningSourceCannotFit()
    {
        foreach (var mode in Modes)
        foreach (bool kept in new[] { true, false })
        WithMutation("two-title", (parts, xml) =>
        {
            XElement body = xml.Root!.Element(W + "body")!;
            XElement[] paragraphs = body.Elements(W + "p").ToArray();
            XElement outgoing = paragraphs[0].Element(W + "pPr")!.Element(W + "sectPr")!;
            XElement incoming = body.Element(W + "sectPr")!;
            foreach (XElement section in new[] { outgoing, incoming })
            {
                section.Element(W + "pgSz")!.ReplaceAttributes(new XAttribute(W + "w", 9600), new XAttribute(W + "h", 8000));
                section.Element(W + "pgMar")!.ReplaceAttributes(new XAttribute(W + "top", 800), new XAttribute(W + "bottom", 800),
                    new XAttribute(W + "left", 800), new XAttribute(W + "right", 800),
                    new XAttribute(W + "header", 400), new XAttribute(W + "footer", 400));
            }

            incoming.Element(W + "type")!.SetAttributeValue(W + "val", "continuous");
            incoming.Add(new XElement(W + "cols", new XAttribute(W + "num", 2), new XAttribute(W + "space", 800)),
                new XElement(W + "pgNumType", new XAttribute(W + "start", 1)));
            AddFooter(parts, incoming, "default", "INCOMING DEFAULT ", appendPage: true);
            AddFooter(parts, incoming, "first", "INCOMING FIRST ", appendPage: true);
            for (int line = 1; line <= 23; line++)
                paragraphs[0].AddBeforeSelf(SectionRestartParagraph($"OUTGOING {line:00}"));
            paragraphs[0].ReplaceWith(new XElement(W + "p", new XElement(W + "pPr", SectionRestartSpacing(), new XElement(outgoing))));

            var first = SectionRestartParagraph("INCOMING ONE");
            if (kept)
            {
                first.Element(W + "pPr")!.Add(new XElement(W + "keepLines"));
                for (int line = 2; line <= 6; line++)
                    first.Add(new XElement(W + "r", new XElement(W + "br"), new XElement(W + "t", $"INCOMING {line:00}")));
            }

            paragraphs[1].ReplaceWith(first, SectionRestartParagraph("AFTER OPENING"),
                SectionRestartParagraph("INCOMING CONTINUATION", pageBreak: true));
        }, path =>
        {
            var pages = Render(path, mode);
            TestAssert.Equal(3, pages.Length);
            TestAssert.Contains("FIRST SECTION DEFAULT", Text(pages[0]));
            TestAssert.DoesNotContain("INCOMING ONE", Text(pages[0]));
            TestAssert.Contains("INCOMING ONE", Text(pages[1]));
            TestAssert.Contains("INCOMING CONTINUATION", Text(pages[2]));
            var (first, continuation) = kept ? (1, 2) : (2, 3);
            TestAssert.Contains($"INCOMING FIRST {first}", Text(pages[1]));
            TestAssert.Contains($"INCOMING DEFAULT {continuation}", Text(pages[2]));
        });
    }

    private static XElement SectionRestartSpacing() => new(W + "spacing",
        new XAttribute(W + "before", 0), new XAttribute(W + "after", 0),
        new XAttribute(W + "line", 240), new XAttribute(W + "lineRule", "exact"));

    private static XElement SectionRestartParagraph(string text, bool pageBreak = false) => new(W + "p",
        new XElement(W + "pPr", pageBreak ? new XElement(W + "pageBreakBefore") : null, SectionRestartSpacing()),
        new XElement(W + "r", new XElement(W + "t", text)));

    private static XElement CreateSectionRestartPicture(Dictionary<string, byte[]> parts, int sizePoints)
    {
        XElement container = XElement.Parse($"""
            <w:p xmlns:w="{W}" xmlns:r="{R}" xmlns:wp="{OoxNamespaces.WordprocessingDrawingNamespace}"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
              {TestFixtures.DocxInlinePngRun}
            </w:p>
            """);
        var extent = container.Descendants(OoxNamespaces.WordprocessingDrawingNamespace + "extent").Single();
        extent.SetAttributeValue("cx", sizePoints * 12700);
        extent.SetAttributeValue("cy", sizePoints * 12700);
        var relationships = XDocument.Parse(Encoding.UTF8.GetString(parts["word/_rels/document.xml.rels"]));
        relationships.Root!.Add(new XElement(relationships.Root.Name.Namespace + "Relationship",
            new XAttribute("Id", "rIdImage1"), new XAttribute("Target", "media/section-picture.png"),
            new XAttribute("Type", R.NamespaceName + "/image")));
        parts["word/_rels/document.xml.rels"] = Encoding.UTF8.GetBytes(relationships.ToString());
        var types = XDocument.Parse(Encoding.UTF8.GetString(parts["[Content_Types].xml"]));
        types.Root!.Add(new XElement(types.Root.Name.Namespace + "Override",
            new XAttribute("PartName", "/word/media/section-picture.png"), new XAttribute("ContentType", "image/png")));
        parts["[Content_Types].xml"] = Encoding.UTF8.GetBytes(types.ToString());
        parts["word/media/section-picture.png"] = TestFixtures.CreateTinyStoredRgbPng();
        return container.Element(W + "r")!;
    }

    public static void DocxDuplicateBookmarkUsesAuthoredOrderAndKeepsFirstRepeatedPlacement()
    {
        foreach (var mode in Modes)
        {
            var canonical = RenderRepeated(mode, earlierId: null, complete: true);
            TestAssert.Equal(2, canonical.Length);
            foreach (var page in canonical)
            {
                TestAssert.Contains("FIRST SECTION DEFAULT", Text(page));
                TestAssert.Contains("Table heading", Text(page));
            }
            TestAssert.True(canonical[0].Annotations.Select(link => link.Destination?.PageIndex).SequenceEqual(
                new int?[] { 1, 0, 0 }), "Repeated headers and table headings target their first placement.");
            foreach (var (id, complete, expectedPage) in new[] { ("999", true, 1), ("00", true, 0), ("999", false, 0) })
            {
                var pages = RenderRepeated(mode, id, complete);
                TestAssert.True(pages.Select(page => page.Content).SequenceEqual(canonical.Select(page => page.Content)),
                    "Bookmark precedence preserves the visible pages.");
                TestAssert.True(pages[0].Annotations.Select(link => link.Destination?.PageIndex).SequenceEqual(
                    new int?[] { expectedPage, 0, 0 }), "Only complete ranges with distinct IDs use authored order.");
                TestAssert.True(pages[0].Annotations.Skip(1).SequenceEqual(canonical[0].Annotations.Skip(1)),
                    "Repeated destinations keep their coordinates and hit regions.");
            }
        }

        static PdfPage[] RenderRepeated(OoxPdfDocxMarkupMode mode, string? earlierId, bool complete)
        {
            PdfPage[] pages = [];
            WithMutation("bookmark-before", (parts, xml) =>
            {
                var body = xml.Root!.Element(W + "body")!;
                var paragraphs = body.Elements(W + "p").ToArray();
                if (earlierId is not null)
                    paragraphs[0].AddFirst(Start("Target", earlierId), complete ? End(earlierId) : null);
                paragraphs[0].Add(Link("StaticHeading", "Static link"), Link("TableHeading", "Table link"));
                paragraphs[1].ReplaceWith(new XElement(W + "tbl",
                    new XElement(W + "tblPr", new XElement(W + "tblW", new XAttribute(W + "type", "dxa"), new XAttribute(W + "w", 4000))),
                    new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", 4000))),
                    new XElement(W + "tr", new XElement(W + "trPr", new XElement(W + "tblHeader")),
                        Cell("Table heading", Start("TableHeading", "71"), End("71"))),
                    new XElement(W + "tr", Cell("Table body one")),
                    new XElement(W + "tr", Cell("Table body two",
                        new XElement(W + "pPr", new XElement(W + "pageBreakBefore"))))));
                var section = body.Element(W + "sectPr")!;
                section.AddFirst(new XElement(W + "headerReference", new XAttribute(W + "type", "default"), new XAttribute(R + "id", "hdr1")));
                var header = XDocument.Parse(Encoding.UTF8.GetString(parts["word/hdr1.xml"]));
                header.Root!.Element(W + "p")!.AddFirst(Start("StaticHeading", "70"), End("70"));
                parts["word/hdr1.xml"] = Encoding.UTF8.GetBytes(header.ToString());
            }, path => pages = Render(path, mode));
            return pages;
        }

        static XElement Link(string name, string text) =>
            new(W + "hyperlink", new XAttribute(W + "anchor", name), new XElement(W + "r", new XElement(W + "t", text)));
        static XElement Start(string name, string id) =>
            new(W + "bookmarkStart", new XAttribute(W + "name", name), new XAttribute(W + "id", id));
        static XElement End(string id) => new(W + "bookmarkEnd", new XAttribute(W + "id", id));
        static XElement Cell(string text, params XElement[] metadata)
        {
            XElement paragraph = Paragraph(text);
            paragraph.AddFirst(metadata);
            return new XElement(W + "tc", paragraph);
        }
    }

    public static void DocxSectionNavigationDoesNotBackfillAnUndefinedFirstHeader()
    {
        foreach (var mode in Modes)
        WithMutation("two-title", (_, xml) => {
            xml.Root!.Element(W+"body")!.Element(W+"sectPr")!.Elements(W+"headerReference")
                .Where(e => (string?)e.Attribute(W+"type") == "first").Remove();
        }, path => {
            PdfPage[] pages = Renderer(mode).RenderPagesAsync(DocxTests.ReadDocx(path, mode), null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(2, pages.Length);
            TestAssert.Contains("FIRST SECTION DEFAULT", Text(pages[0]));
            TestAssert.True(!Text(pages[1]).Contains("SECOND SECTION"), "An undefined first variant must not select the default header.");
            TestAssert.Contains("SECTION TWO", Text(pages[1]));
        });
    }

    public static void DocxIncomingSectionParityKeepsBlankPagesAndPhysicalTargets()
    {
        foreach (var mode in Modes)
        foreach (var (outgoing, incoming, extraBodyPage, pageCount, blankPage) in new[]
        {
            ("nextPage", "oddPage", false, 3, 1),
            ("oddPage", "nextPage", false, 2, -1),
            ("nextPage", "evenPage", true, 4, 2),
            ("evenPage", "nextPage", true, 3, -1),
            ("nextPage", "evenPage", false, 2, -1)
        })
        WithMutation("two-title", (parts, xml) =>
        {
            var body = xml.Root!.Element(W + "body")!;
            var paragraphs = body.Elements(W + "p").ToArray();
            var first = paragraphs[0].Element(W + "pPr")!.Element(W + "sectPr")!;
            var following = body.Element(W + "sectPr")!;
            first.Element(W + "type")!.SetAttributeValue(W + "val", outgoing);
            following.Element(W + "type")!.SetAttributeValue(W + "val", incoming);
            AddFooter(parts, first, "default", "PUBLIC PARITY FOOTER");
            LinkToSection(paragraphs[0], paragraphs[1], "PublicParityTarget");
            if (extraBodyPage)
            {
                first.Remove();
                var extra = Paragraph("PUBLIC EXTRA BODY PAGE");
                extra.AddFirst(new XElement(W + "pPr", first));
                paragraphs[0].AddAfterSelf(Break(), extra);
            }
        }, path =>
        {
            var pages = Renderer(mode).RenderPagesAsync(DocxTests.ReadDocx(path, mode), null, default)
                .ToBlockingEnumerable().ToArray();
            TestAssert.Equal(pageCount, pages.Length);
            TestAssert.Contains("PUBLIC PARITY FOOTER", Text(pages[0]));
            TestAssert.Contains("SECTION TWO", Text(pages[^1]));
            TestAssert.Contains("SECOND SECTION FIRST", Text(pages[^1]));
            TestAssert.Equal(pageCount - 1, pages[0].Annotations.Single().Destination?.PageIndex);
            if (extraBodyPage) TestAssert.Contains("PUBLIC EXTRA BODY PAGE", Text(pages[1]));
            if (blankPage >= 0)
            {
                var blank = pages[blankPage];
                TestAssert.Equal(string.Empty, blank.Content);
                TestAssert.Equal(0, blank.Images.Count);
                TestAssert.Equal(0, blank.Annotations.Count);
            }
        });
    }

    public static void DocxIncomingNextPageKeepsPaperAndNumberingAfterContinuousSection()
    {
        foreach (var mode in Modes)
        foreach (bool explicitType in new[] { true, false })
        WithMutation("two-title", (parts, xml) =>
        {
            var body = xml.Root!.Element(W + "body")!;
            var paragraphs = body.Elements(W + "p").ToArray();
            var first = paragraphs[0].Element(W + "pPr")!.Element(W + "sectPr")!;
            var following = body.Element(W + "sectPr")!;
            first.Element(W + "type")!.SetAttributeValue(W + "val", "continuous");
            if (explicitType)
                following.Element(W + "type")!.SetAttributeValue(W + "val", "nextPage");
            else
                following.Element(W + "type")!.Remove();
            following.Element(W + "pgSz")!.SetAttributeValue(W + "w", "10800");
            following.Add(new XElement(W + "pgNumType", new XAttribute(W + "start", "40")));
            paragraphs[1].Add(RunText(" BODY PAGE "), Field("PAGE"), RunText(" END"));
            LinkToSection(paragraphs[0], paragraphs[1], "PublicNextPageTarget");
            following.AddFirst(new XElement(W + "footerReference", new XAttribute(W + "type", "first"),
                new XAttribute(R + "id", "first-page-counter")));
            AddStoryPart(parts, "first-page-counter", "footer",
                new XElement(W + "ftr", new XElement(W + "p", RunText("FOOTER "), Field("PAGE"),
                    RunText(" OF "), Field("NUMPAGES"))));
        }, path =>
        {
            var pages = Renderer(mode).RenderPagesAsync(DocxTests.ReadDocx(path, mode), null, default)
                .ToBlockingEnumerable().ToArray();
            TestAssert.Equal(2, pages.Length);
            TestAssert.Equal(612d, pages[0].Width);
            TestAssert.Equal(540d, pages[1].Width);
            TestAssert.Contains("FIRST SECTION DEFAULT", Text(pages[0]));
            string following = Text(pages[1]);
            TestAssert.Contains("SECOND SECTION FIRST", following);
            TestAssert.Contains("BODY PAGE 40 END", following);
            TestAssert.Contains("FOOTER 40 OF 2", following);
            TestAssert.Equal(1, pages[0].Annotations.Single().Destination?.PageIndex);
        });
    }

    public static void DocxImplicitFinalSectionUsesItsOwnDefaults()
    {
        foreach (var mode in Modes)
        foreach (var firstStart in new[] { "oddPage", "continuous" })
        {
            PdfPage[] explicitPages = Render(omit: false);
            PdfPage[] implicitPages = Render(omit: true);
            TestAssert.Equal((540d, 612d), (implicitPages[0].Width, implicitPages[1].Width));
            TestAssert.Contains("SECTION TWO", Text(implicitPages[1]));
            TestAssert.Equal(1, implicitPages[0].Annotations.Single().Destination?.PageIndex);
            TestAssert.True(explicitPages.Select(page => page.Content).SequenceEqual(implicitPages.Select(page => page.Content)),
                "Omitting the final section properties preserves the default incoming page and inherited header.");

            PdfPage[] Render(bool omit)
            {
                PdfPage[] pages = [];
                WithMutation("two-default", (_, xml) =>
                {
                    var body = xml.Root!.Element(W + "body")!;
                    var paragraphs = body.Elements(W + "p").ToArray();
                    var first = paragraphs[0].Element(W + "pPr")!.Element(W + "sectPr")!;
                    first.Element(W + "type")!.SetAttributeValue(W + "val", firstStart);
                    first.Element(W + "pgSz")!.SetAttributeValue(W + "w", "10800");
                    var final = body.Element(W + "sectPr")!;
                    if (omit) final.Remove();
                    else final.RemoveNodes();
                    LinkToSection(paragraphs[0], paragraphs[1], "ImplicitFinalTarget");
                }, path =>
                {
                    pages = Renderer(mode).RenderPagesAsync(DocxTests.ReadDocx(path, mode), null, default)
                        .ToBlockingEnumerable().ToArray();
                });
                TestAssert.Equal(2, pages.Length);
                return pages;
            }
        }
    }

    public static void DocxRomanSectionNumbersKeepInheritedFooterAndPhysicalPageOwners() =>
        CheckFormattedSectionNumbers(("lowerRoman", 3, "iii"), ("upperRoman", 7, "VII"));

    public static void DocxAlphabeticSectionNumbersKeepInheritedFooterAndPhysicalPageOwners() =>
        CheckFormattedSectionNumbers(("lowerLetter", 28, "bb"), ("upperLetter", 52, "ZZ"));

    public static void DocxDashedSectionNumbersKeepInheritedFooterAndPhysicalPageOwners() =>
        CheckFormattedSectionNumbers(("decimal", 3, "3"), ("numberInDash", 21, "- 21 -"));

    public static void DocxAlphabeticPageFieldsKeepRepeatedFolioLengthBounded()
    {
        var field = new DocxTextRun("{PAGE}", 11, null, false, false, false, null, null)
        {
            FieldKind = DocxFieldKind.Page
        };
        var lastLetterFolio = new DocxPageNumber(832, Format: DocxCounterFormat.AlphabeticUpper);
        TestAssert.Equal(new string('Z', 32), DocxFieldText.Resolve(field, field.Text, lastLetterFolio, null));
        TestAssert.Equal("833", DocxFieldText.Resolve(field, field.Text, lastLetterFolio with { Physical = 833 }, null));
        TestAssert.Equal("0", DocxFieldText.Resolve(field, field.Text, lastLetterFolio with { Physical = 1, Offset = -1 }, null));
    }

    private static void CheckFormattedSectionNumbers(
        (string Format, int Start, string Folio) firstNumbering,
        (string Format, int Start, string Folio) secondNumbering)
    {
        foreach (var mode in Modes)
        WithMutation("two-title", (parts, xml) =>
        {
            var body = xml.Root!.Element(W + "body")!;
            var paragraphs = body.Elements(W + "p").ToArray();
            var first = paragraphs[0].Element(W + "pPr")!.Element(W + "sectPr")!;
            var second = body.Element(W + "sectPr")!;
            first.SetElementValue(W + "type", null);
            second.Element(W + "type")!.SetAttributeValue(W + "val", "nextPage");
            foreach (var section in new[] { first, second })
            {
                section.Element(W + "titlePg")?.Remove();
                section.Elements(W + "footerReference").Remove();
            }
            first.Add(new XElement(W + "pgNumType", new XAttribute(W + "fmt", firstNumbering.Format), new XAttribute(W + "start", firstNumbering.Start)));
            second.Add(new XElement(W + "pgNumType", new XAttribute(W + "fmt", secondNumbering.Format), new XAttribute(W + "start", secondNumbering.Start)));
            first.AddFirst(new XElement(W + "footerReference", new XAttribute(W + "type", "default"),
                new XAttribute(R + "id", "formatted-footer")));
            AddStoryPart(parts, "formatted-footer", "footer", new XElement(W + "ftr",
                new XElement(W + "p", RunText("FOLIO "), Field("PAGE"), RunText(" OF "), Field("NUMPAGES"))));
            foreach (var paragraph in paragraphs)
                paragraph.Add(RunText(" PAGE "), Field("PAGE"), RunText(" OVERRIDE "), Field(@"PAGE \* Arabic"), RunText(" END"));
            LinkToSection(paragraphs[0], paragraphs[1], "FormattedPhysicalTarget");
        }, path =>
        {
            PdfPage[] pages = Render(path, mode);
            TestAssert.Equal(2, pages.Length);
            TestAssert.Contains(FormattableString.Invariant($"PAGE {firstNumbering.Folio} OVERRIDE {firstNumbering.Start} END"), Text(pages[0]));
            TestAssert.Contains(FormattableString.Invariant($"PAGE {secondNumbering.Folio} OVERRIDE {secondNumbering.Start} END"), Text(pages[1]));
            TestAssert.Contains($"FOLIO {firstNumbering.Folio} OF 2", Text(pages[0]));
            TestAssert.Contains($"FOLIO {secondNumbering.Folio} OF 2", Text(pages[1]));
            TestAssert.Equal(1, pages[0].Annotations.Single().Destination?.PageIndex);
        });
    }

    public static void DocxZeroPageNumbersKeepSectionAndPhysicalPageOwners()
    {
        foreach (var mode in Modes)
        foreach (bool startsInFirstSection in new[] { true, false })
        WithMutation("two-title", (parts, xml) =>
        {
            var body = xml.Root!.Element(W + "body")!;
            var paragraphs = body.Elements(W + "p").ToArray();
            var first = paragraphs[0].Element(W + "pPr")!.Element(W + "sectPr")!;
            var second = body.Element(W + "sectPr")!;
            second.Element(W + "titlePg")?.Remove();
            first.Add(new XElement(W + "pgNumType", new XAttribute(W + "start", startsInFirstSection ? 0 : 1)));
            second.Add(new XElement(W + "pgNumType", new XAttribute(W + "start", startsInFirstSection ? 1 : 0)));
            var settings = XDocument.Parse(Encoding.UTF8.GetString(parts["word/settings.xml"]));
            settings.Root!.SetElementValue(W + "evenAndOddHeaders", string.Empty);
            parts["word/settings.xml"] = Encoding.UTF8.GetBytes(settings.ToString());
            foreach (var section in new[] { first, second })
            {
                section.AddFirst(new XElement(W + "headerReference", new XAttribute(W + "type", "even"),
                    new XAttribute(R + "id", "even-owner")));
                foreach (string type in new[] { "default", "even" })
                    section.AddFirst(new XElement(W + "footerReference", new XAttribute(W + "type", type),
                        new XAttribute(R + "id", "zero-folio")));
            }
            AddStoryPart(parts, "even-owner", "header", new XElement(W + "hdr", Paragraph("EVEN HEADER OWNER")));
            AddStoryPart(parts, "zero-folio", "footer", new XElement(W + "ftr",
                new XElement(W + "p", RunText("FOLIO "), Field("PAGE"), RunText(" OF "), Field("NUMPAGES"))));
            foreach (var paragraph in paragraphs) paragraph.Add(RunText(" PAGE "), Field("PAGE"), RunText(" END"));
            LinkToSection(paragraphs[0], paragraphs[1], "ZeroNumberPhysicalTarget");
        }, path =>
        {
            PdfPage[] pages = Render(path, mode);
            TestAssert.Equal(2, pages.Length);
            int zeroPage = startsInFirstSection ? 0 : 1;
            string zeroText = Text(pages[zeroPage]);
            TestAssert.Contains("EVEN HEADER OWNER", zeroText);
            TestAssert.Contains("PAGE 0 END", zeroText);
            TestAssert.Contains("FOLIO 0 OF 2", zeroText);
            string oneText = Text(pages[1 - zeroPage]);
            TestAssert.Contains(startsInFirstSection ? "SECOND SECTION DEFAULT" : "FIRST SECTION DEFAULT", oneText);
            TestAssert.Contains("PAGE 1 END", oneText);
            TestAssert.Contains("FOLIO 1 OF 2", oneText);
            TestAssert.Equal(1, pages[0].Annotations.Single().Destination?.PageIndex);
        });
    }

    private static XElement RunText(string text) => new(W + "r",
        new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text));

    private static XElement Field(string instruction) =>
        new(W + "fldSimple", new XAttribute(W + "instr", instruction), RunText("900"));

    private static void LinkToSection(XElement from, XElement to, string anchor)
    {
        from.Add(new XElement(W + "hyperlink", new XAttribute(W + "anchor", anchor),
            new XElement(W + "r", new XElement(W + "t", "Follow"))));
        to.AddFirst(new XElement(W + "bookmarkStart", new XAttribute(W + "id", "9"), new XAttribute(W + "name", anchor)));
        to.Add(new XElement(W + "bookmarkEnd", new XAttribute(W + "id", "9")));
    }

    public static void DocxParagraphEndBookmarksFollowTheFinalWrappedPage()
    {
        foreach (var mode in Modes)
        WithMutation("bookmark-after", (_, xml) => {
            XElement body = xml.Root!.Element(W+"body")!;
            body.Elements(W+"p").Last().Descendants(W+"t").Single().Value = string.Join(" ", Enumerable.Repeat("TARGET PARAGRAPH", 90));
            XElement section = body.Element(W+"sectPr")!;
            section.Element(W+"pgSz")!.SetAttributeValue(W+"h", "6000");
            section.Element(W+"pgSz")!.SetAttributeValue(W+"w", "6000");
        }, path => CheckFinalTextDestination(path, mode, expectMultiplePages: true));
    }

    public static void DocxParagraphEndBookmarksIgnoreHiddenTrailingText()
    {
        foreach (var mode in Modes)
        WithMutation("bookmark-after", (_, xml) => {
            var anchor = xml.Descendants(W+"bookmarkStart").Single();
            anchor.AddBeforeSelf(new XElement(W+"r", new XElement(W+"rPr", new XElement(W+"vanish")), new XElement(W+"t", "HIDDEN TRAILING TEXT")));
        }, path => CheckFinalTextDestination(path, mode, expectMultiplePages: false));
    }

    public static void DocxParagraphEndBookmarksResolveUnpaintedTrailingWhitespace()
    {
        foreach (var mode in Modes)
        foreach (bool separateRun in new[] { false, true })
        foreach (bool wrapped in new[] { false, true })
        WithMutation("bookmark-after", (_, xml) => {
            var anchor = xml.Descendants(W+"bookmarkStart").Single();
            var text = anchor.Parent!.Descendants(W+"t").Single();
            if (wrapped)
            {
                text.Value = string.Join(" ", Enumerable.Repeat("TARGET PARAGRAPH", 90));
                var size = xml.Descendants(W+"sectPr").Single().Element(W+"pgSz")!;
                size.SetAttributeValue(W+"h", "6000");
                size.SetAttributeValue(W+"w", "6000");
            }
            if (separateRun)
                anchor.AddBeforeSelf(new XElement(W+"r", new XElement(W+"t",
                    new XAttribute(XNamespace.Xml+"space", "preserve"), "   ")));
            else
            {
                text.SetAttributeValue(XNamespace.Xml+"space", "preserve");
                text.Value += "   ";
            }
        }, path => CheckFinalTextDestination(path, mode, expectMultiplePages: wrapped, exactEndpoint: false));
    }

    public static void DocxParagraphEndBookmarksPreserveMissingTargetFallback()
    {
        WithMutation("bookmark-after", (_, xml) => xml.Descendants(W+"bookmarkStart").Remove(), path => {
            PdfPage[] pages = Renderer(OoxPdfDocxMarkupMode.Final).RenderPagesAsync(DocxTests.ReadDocx(path, OoxPdfDocxMarkupMode.Final), null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(0, pages.Sum(page => page.Annotations.Count));
            TestAssert.Contains("TARGET PARAGRAPH", Text(pages[1]));
        });
    }

    public static void DocxBodyBookmarksFollowTheirPlacedParagraph()
    {
        foreach (var mode in Modes)
        {
            var control = RenderWithBookmarkOutsideParagraph(false, mode);
            var candidate = RenderWithBookmarkOutsideParagraph(true, mode);
            TestAssert.Equal(2, candidate.Length);
            TestAssert.Contains("TARGET PARAGRAPH", Text(candidate[1]));
            TestAssert.True(control.Select(Text).SequenceEqual(candidate.Select(Text)),
                "Moving the markers preserves the text on each page.");
            var destination = candidate[0].Annotations.Single().Destination;
            TestAssert.True(destination is { PageIndex: 1 }, "The body bookmark follows the target across pageBreakBefore.");
            TestAssert.Equal(control[0].Annotations.Single().Destination, destination);
        }

        static PdfPage[] RenderWithBookmarkOutsideParagraph(bool outside, OoxPdfDocxMarkupMode mode)
        {
            PdfPage[]? pages = null;
            WithMutation("bookmark-before", (_, xml) => {
                (XElement start, XElement end, XElement target) = BookmarkSource(xml);
                target.ElementsBeforeSelf(W + "p").Last().Remove();
                target.Element(W + "pPr")?.Remove();
                target.AddFirst(new XElement(W + "pPr", new XElement(W + "pageBreakBefore")));
                if (outside) MoveBookmarkOutside(start, end, target);
            }, path => pages = Render(path, mode));
            return pages!;
        }
    }

    public static void DocxBlockBookmarksFollowPlacedCellAndStoryParagraphs()
    {
        foreach (var mode in Modes)
        foreach (string container in new[] { "nested-cell", "header", "footnote" })
        {
            PdfPage[] inline = RenderTarget(container, blockMarkers: false, mode);
            PdfPage[] block = RenderTarget(container, blockMarkers: true, mode);
            TestAssert.True(inline.Select(Text).SequenceEqual(block.Select(Text)),
                "The same paragraph content stays on the same pages.");
            var destination = block[0].Annotations.Single().Destination!.Value;
            TestAssert.Equal(inline[0].Annotations.Single().Destination, block[0].Annotations.Single().Destination);
            TestAssert.Contains("TARGET PARAGRAPH", Text(block[destination.PageIndex]));
        }
    }

    public static void DocxBlockBookmarksFollowPaintedTableRowsAcrossStories()
    {
        foreach (var mode in Modes)
        foreach (string container in new[] { "nested-cell", "header", "footer", "footnote", "endnote" })
        {
            PdfPage[] inline = RenderTarget(container, blockMarkers: false, mode, tableTarget: true);
            PdfPage[] block = RenderTarget(container, blockMarkers: true, mode, tableTarget: true);
            TestAssert.True(inline.Select(page => page.Content).SequenceEqual(block.Select(page => page.Content)),
                $"Moving the {container} table bookmark must retain the same page paint in {mode}.");
            var links = block[0].Annotations.Where(annotation => annotation.Destination.HasValue).ToArray();
            TestAssert.Equal(1, links.Length);
            PdfLinkDestination destination = links[0].Destination!.Value;
            PdfPage targetPage = block[destination.PageIndex];
            TestAssert.Contains("TARGET PARAGRAPH", Text(targetPage));
            var fill = DocxParagraphShadingTests.ReadRectangles(targetPage.Content).Single(rect => rect.Color == "CC9944");
            TestAssert.True(Math.Abs(destination.Left!.Value - fill.X) < .001d &&
                Math.Abs(destination.Top!.Value - fill.Y - fill.Height) < .001d,
                $"The {container} destination tracks the painted upper-left row corner in {mode}.");
            if (mode == OoxPdfDocxMarkupMode.AllMarkup)
                TestAssert.True(block.Select(Text).Any(text => text.Contains("REVIEW COMMENT", StringComparison.Ordinal)),
                    "The Review control must exercise a printed balloon.");
        }
    }

    public static void DocxFloatingBoxTableRangeBookmarksFollowPaintedRows() =>
        CheckFloatingBoxTableRangeBookmarks(["body", "header", "footer"]);

    public static void DocxFloatingNoteBoxesKeepInkAndRangeDestinationsInPrintedFrame() =>
        CheckFloatingBoxTableRangeBookmarks(["footnote", "endnote"]);

    public static void DocxFloatingBoxHyperlinksFollowThePrintedClip() => CheckTableAndBoxLinkClips(tableDepth: 0);

    public static void DocxFloatingBoxTableHyperlinksFollowCellAndAncestorClips()
    {
        CheckTableAndBoxLinkClips(tableDepth: 1);
        CheckTableAndBoxLinkClips(tableDepth: 2);
    }

    public static void DocxBodyTableHyperlinksFollowCellAndAncestorClips()
    {
        CheckTableAndBoxLinkClips(tableDepth: 1, "body");
        CheckTableAndBoxLinkClips(tableDepth: 2, "body");
    }

    public static void DocxStoryTableHyperlinksFollowPrintedCellClips()
    {
        foreach (string story in new[] { "header", "footer", "footnote", "endnote" })
            CheckTableAndBoxLinkClips(tableDepth: 1, story);
    }

    public static void DocxInlineBoxTableHyperlinksFollowPrintedCellClips() => CheckTableAndBoxLinkClips(tableDepth: 1, "inline");

    public static void DocxInlineFooterBoxLinksFollowThePrintedViewport()
    {
        const string footerPart = "word/inline-box-footer.xml";
        const string uri = "https://example.invalid/inline-footer-clip";
        string fixture = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases",
            "InlineBoxMath", "inline-box-review-footer.docx"));
        var fonts = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (var mode in Modes)
        {
            PdfPage original = Render(fixture, mode);
            PdfPage fitting = RenderLinked(clipped: false);
            TestAssert.Equal(original.Content, fitting.Content);
            var fittingClip = ReadLinkedTextClip(fitting);
            var fittingLink = fitting.Annotations.Single(link => link.Uri == uri);
            TestAssert.True(fittingLink.X > fittingClip.X && fittingLink.X + fittingLink.Width < fittingClip.X + fittingClip.Width,
                "The full authored label keeps its link inside the fitting footer box.");

            PdfPage clipped = RenderLinked(clipped: true);
            var clippedFrame = ReadLinkedTextClip(clipped);
            var clippedLinks = clipped.Annotations.Where(link => link.Uri == uri).ToArray();
            TestAssert.True(clippedLinks.Length != 0, "The remaining painted part of the linked text is clickable.");
            foreach (var link in clippedLinks)
            {
                TestAssert.True(link.X >= clippedFrame.X && link.Width > 0d &&
                    Math.Abs(link.X + link.Width - clippedFrame.X - clippedFrame.Width) < .002d,
                    "The clickable text stops at the same physical right edge as its paint.");
            }

            PdfPage RenderLinked(bool clipped)
            {
                PdfPage? output = null;
                WithDocumentMutation(fixture, (parts, document) =>
                {
                    var footer = XDocument.Parse(Encoding.UTF8.GetString(parts[footerPart]));
                    var paragraph = footer.Descendants(W + "txbxContent").Single().Element(W + "p")!;
                    var run = paragraph.Elements(W + "r").First();
                    run.ReplaceWith(new XElement(W + "hyperlink", new XAttribute(R + "id", "rIdPublicProbe"), new XElement(run)));
                    if (clipped)
                    {
                        // Keep the frame on paper in Review when the narrow text wraps.
                        document.Descendants(W + "pgMar").Single().SetAttributeValue(W + "footer", 1440);
                        XNamespace wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
                        footer.Descendants(wps + "bodyPr").Single().SetAttributeValue("lIns", 212 * 12700);
                    }
                    parts[footerPart] = Encoding.UTF8.GetBytes(footer.ToString());
                    XNamespace rel = "http://schemas.openxmlformats.org/package/2006/relationships";
                    var relationships = new XElement(rel + "Relationships", new XElement(rel + "Relationship",
                        new XAttribute("Id", "rIdPublicProbe"), new XAttribute("Type", R.NamespaceName + "/hyperlink"),
                        new XAttribute("Target", uri), new XAttribute("TargetMode", "External")));
                    parts["word/_rels/inline-box-footer.xml.rels"] = Encoding.UTF8.GetBytes(relationships.ToString());
                }, path => output = Render(path, mode));
                return output ?? throw new InvalidOperationException("The linked footer was not rendered.");
            }
        }

        PdfPage Render(string path, OoxPdfDocxMarkupMode mode) => new DocxRenderer(fonts, mode,
            mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
            .RenderPagesAsync(DocxTests.ReadDocx(path, mode), null, default).ToBlockingEnumerable().Single();

        static PdfRectangle ReadLinkedTextClip(PdfPage page) =>
            DocxNoteClippingTests.ReadPhysicalPaintFrames(page).First(frame => frame.Clip.Width < page.Width / 2d &&
                DocxCommentsTests.ReadEmbeddedGlyphTextShows(new PdfPage(page.Width, page.Height, frame.Block, page.Fonts))
                    .Any(show => show.Text.StartsWith("Before", StringComparison.Ordinal))).Clip;
    }

    private static void CheckTableAndBoxLinkClips(int tableDepth, string placement = "floating")
    {
        const string prose = "PUBLIC PROSE TARGET";
        const string proseUri = "https://example.invalid/box-link/prose";
        const string mathUri = "https://example.invalid/box-link/math";
        string fixture = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases",
            "TableGridOrigins", "Containers", "floating-table-ordered.docx"));
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace m = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        bool inNote = placement is "footnote" or "endnote";
        foreach (var mode in Modes)
        {
            string context = $"{mode}, table depth {tableDepth}, {placement}";
            double scale = 1d;
            double fullHeight = placement == "floating" ? 100d : 140d;
            PdfPage tall = Render(fullHeight);
            var (baseline, tallClip) = FindProseFrame(tall);
            var fullLink = tall.Annotations.Single(link => link.Uri == proseUri);
            TestAssert.True(tall.Annotations.Count(link => link.Uri == mathUri) == 1, "The fitting math link is visible: " + context);

            // Cut the source clip through the uppercase linked glyphs. The
            // positive case should keep an actionable rectangle inside it.
            double partialHeight = fullHeight - (baseline + 4d * scale - tallClip.Y) / (inNote ? 1d : scale);
            TestAssert.True(partialHeight > 16d && partialHeight < fullHeight, context);
            PdfPage partial = Render(partialHeight);
            var (partialBaseline, partialClip) = FindProseFrame(partial);
            var partialLink = partial.Annotations.Single(link => link.Uri == proseUri);
            TestAssert.True(partialBaseline < partialClip.Y && partialLink.Height < fullLink.Height &&
                Math.Abs(partialLink.Y - partialClip.Y) < .002d &&
                partialLink.Y + partialLink.Height <= partialClip.Y + partialClip.Height + .002d, context);
            TestAssert.Equal(0, partial.Annotations.Count(link => link.Uri == mathUri));

            PdfPage shortBox = Render(16d);
            var (hiddenBaseline, shortClip) = FindProseFrame(shortBox);
            TestAssert.True(shortClip.Y > hiddenBaseline + 12d * scale, context);
            TestAssert.Equal(0, shortBox.Annotations.Count(link => link.Uri is proseUri or mathUri));

            PdfPage Render(double height)
            {
                PdfPage? result = null;
                WithDocumentMutation(fixture, (parts, document) =>
                {
                    var anchor = document.Descendants(wp + "anchor").Single();
                    anchor.Element(wp + "extent")!.SetAttributeValue("cy", (long)Math.Round((tableDepth == 0 ? height : 145d) * 12700));
                    anchor.Element(wp + "positionH")!.Element(wp + "posOffset")!.SetValue(170 * 12700);
                    var fraction = new XElement(m + "oMath", new XElement(m + "f",
                        new XElement(m + "num", Link("rIdBoxMath", new XElement(m + "r", new XElement(m + "t", "2")))),
                        new XElement(m + "den", new XElement(m + "r", new XElement(m + "t", "7")))));
                    XElement[] content =
                    [
                        Paragraph("PUBLIC BOX CAPTION"), Paragraph("PUBLIC BOX FOLLOWING"), Paragraph("PUBLIC SPACER LINE"),
                        new XElement(W + "p", Link("rIdBoxProse", new XElement(W + "r", new XElement(W + "t", prose)))),
                        new XElement(W + "p", fraction)
                    ];
                    if (tableDepth == 2) content = [ExactHeightTable(fullHeight, content), new XElement(W + "p")];
                    if (tableDepth != 0) content = [ExactHeightTable(height, content), Paragraph("PUBLIC AFTER TABLE")];
                    string relsName = PlaceContent(parts, document, anchor, content);
                    XNamespace relNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
                    var rels = parts.TryGetValue(relsName, out var existing)
                        ? XDocument.Parse(Encoding.UTF8.GetString(existing)) : new XDocument(new XElement(relNamespace + "Relationships"));
                    foreach (var (id, uri) in new[] { ("rIdBoxProse", proseUri), ("rIdBoxMath", mathUri) })
                        rels.Root!.Add(new XElement(rels.Root.Name.Namespace + "Relationship", new XAttribute("Id", id),
                            new XAttribute("Type", R.NamespaceName + "/hyperlink"), new XAttribute("Target", uri),
                            new XAttribute("TargetMode", "External")));
                    parts[relsName] = Encoding.UTF8.GetBytes(rels.ToString());
                }, path =>
                {
                    var story = DocxTests.ReadDocx(path, mode);
                    var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                        : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
                    scale = DocxRenderer.ResolveWordCompatiblePrintScale(story, DocxMarkupContext.FromMode(mode, geometry));
                    if (mode == OoxPdfDocxMarkupMode.AllMarkup) TestAssert.True(scale < 1d, "Review uses its scaled printed frame.");
                    result = new DocxRenderer(resolver, mode, geometry)
                        .RenderPagesAsync(story, null, default).ToBlockingEnumerable().Single();
                });
                return result ?? throw new InvalidOperationException("The mutated document was not rendered.");
            }
        }

        string PlaceContent(Dictionary<string, byte[]> parts, XDocument document, XElement anchor, XElement[] content)
        {
            var paragraph = anchor.Ancestors(W + "p").First();
            switch (placement)
            {
                case "floating":
                case "inline":
                    if (placement == "inline")
                    {
                        anchor.Name = wp + "inline";
                        anchor.Elements().Where(element => element.Name.LocalName is "simplePos" or "positionH" or "positionV" or "wrapNone").Remove();
                    }
                    anchor.Descendants(W + "txbxContent").Single().ReplaceNodes(content);
                    return "word/_rels/document.xml.rels";
                case "body":
                    paragraph.ReplaceWith(content);
                    return "word/_rels/document.xml.rels";
                default:
                    string name = "link-clip-" + placement;
                    if (inNote)
                    {
                        paragraph.ReplaceWith(new XElement(W + "p", new XElement(W + "r",
                            new XElement(W + (placement + "Reference"), new XAttribute(W + "id", 1)))));
                        AddStoryPart(parts, name, placement + "s", new XElement(W + (placement + "s"),
                            new XElement(W + placement, new XAttribute(W + "id", 1), content)));
                    }
                    else
                    {
                        paragraph.Remove();
                        var section = document.Descendants(W + "sectPr").Single();
                        section.AddFirst(new XElement(W + (placement + "Reference"),
                            new XAttribute(W + "type", "default"), new XAttribute(R + "id", name)));
                        AddStoryPart(parts, name, placement, new XElement(W + (placement == "header" ? "hdr" : "ftr"), content));
                    }
                    return "word/_rels/" + name + ".xml.rels";
            }
        }

        static XElement Link(string id, XElement run) => new(W + "hyperlink", new XAttribute(R + "id", id), run);

        static XElement ExactHeightTable(double height, XElement[] content) => new(W + "tbl",
            new XElement(W + "tblPr", new XElement(W + "tblW", new XAttribute(W + "w", 3000), new XAttribute(W + "type", "dxa"))),
            new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", 3000))),
            new XElement(W + "tr", new XElement(W + "trPr", new XElement(W + "trHeight",
                new XAttribute(W + "val", (long)Math.Round(height * 20)), new XAttribute(W + "hRule", "exact"))),
                new XElement(W + "tc", new XElement(W + "tcPr", new XElement(W + "tcW", new XAttribute(W + "w", 3000),
                    new XAttribute(W + "type", "dxa")), new XElement(W + "tcMar", new[] { "top", "bottom", "left", "right" }
                    .Select(side => new XElement(W + side, new XAttribute(W + "w", 0), new XAttribute(W + "type", "dxa"))))), content)));

        static (double Baseline, PdfRectangle Clip) FindProseFrame(PdfPage page) =>
            DocxNoteClippingTests.ReadPhysicalPaintFrames(page).SelectMany(frame =>
                DocxCommentsTests.ReadEmbeddedGlyphTextShows(new PdfPage(page.Width, page.Height, frame.Block, page.Fonts))
                    .Where(show => show.Text.Trim() == prose).Select(show =>
                        (show.Y * frame.Transform.M22 + frame.Transform.M32, frame.Clip))).Single();
    }

    public static void DocxSplitNotesKeepFloatingBoxesWithTheirSourceLines()
    {
        string fixture = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases",
            "TableGridOrigins", "Containers", "floating-table-ordered.docx"));
        var resolver = new PortableRenderingTests.PinnedResolver();
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        int[] anchors = [4, 51, 84];
        foreach (string owner in new[] { "footnote", "endnote" })
        WithDocumentMutation(fixture, (parts, document) =>
        {
            var sourceDrawing = document.Descendants(wp + "anchor").Single().Parent!;
            var sourceParagraph = sourceDrawing.Ancestors(W + "p").First();
            sourceParagraph.ReplaceWith(new XElement(W + "p", new XElement(W + "r",
                new XElement(W + (owner + "Reference"), new XAttribute(W + "id", 1)))));
            var paragraphs = Enumerable.Range(0, 115).Select(index =>
            {
                var paragraph = Paragraph($"Note source line {index:000}.");
                if (!anchors.Contains(index)) return paragraph;
                var drawing = new XElement(sourceDrawing);
                var anchor = drawing.Element(wp + "anchor")!;
                anchor.Element(wp + "docPr")!.SetAttributeValue("id", 200 + index);
                anchor.Element(wp + "extent")!.SetAttributeValue("cy", 40 * 12700);
                anchor.Element(wp + "positionH")!.Element(wp + "posOffset")!.SetValue(170 * 12700);
                anchor.Element(wp + "positionV")!.Element(wp + "posOffset")!.SetValue(0);
                anchor.Descendants(W + "txbxContent").Single().ReplaceNodes(Paragraph($"Box for line {index:000}."));
                paragraph.Add(new XElement(W + "r", drawing));
                return paragraph;
            });
            AddStoryPart(parts, "split-note-" + owner, owner + "s", new XElement(W + (owner + "s"),
                new XElement(W + owner, new XAttribute(W + "id", 1), paragraphs)));
        }, path =>
        {
            foreach (var mode in Modes)
            {
                var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                    : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
                var pages = new DocxRenderer(resolver, mode, geometry)
                    .RenderPagesAsync(DocxTests.ReadDocx(path, mode), null, default).ToBlockingEnumerable().ToArray();
                var shows = pages.SelectMany((page, index) => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                    .Select(show => (Page: index, show.Text, show.X, show.Y))).ToArray();
                var lines = shows.Where(show => show.Text.TrimStart().StartsWith("Note source line ", StringComparison.Ordinal)).ToArray();
                TestAssert.True(lines.Select(line => line.Text.Trim()).SequenceEqual(
                    Enumerable.Range(0, 115).Select(index => $"Note source line {index:000}.")),
                    $"The {owner} lines retain their authored order in {mode}.");
                int previousPage = -1;
                foreach (int anchor in anchors)
                {
                    var line = lines[anchor];
                    var boxes = shows.Where(show => show.Text.Trim() == $"Box for line {anchor:000}.").ToArray();
                    TestAssert.Equal(1, boxes.Length);
                    var box = boxes[0];
                    TestAssert.True(line.Page > previousPage && box.Page == line.Page,
                        $"The {owner} box for line {anchor} belongs to its continued source page in {mode}.");
                    TestAssert.True(box.X > line.X + 100d && Math.Abs(box.Y - line.Y) < 7d,
                        $"The {owner} box for line {anchor} retains its horizontal offset and paragraph top in {mode}.");
                    previousPage = line.Page;
                }
            }
        });
    }

    public static void DocxFloatingBoxMathSurvivesBodyAndStoryPlacement()
    {
        string fixture = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases",
            "TableGridOrigins", "Containers", "floating-table-ordered.docx"));
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace m = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        double finalSize = 0d;
        foreach (string owner in new[] { "body", "header", "footer", "footnote", "endnote" })
        foreach (var mode in Modes)
        {
            string label = owner + "/" + mode;
            string partName = "floating-math-" + owner;
            WithDocumentMutation(fixture, (parts, document) =>
            {
                var body = document.Descendants(W + "body").Single();
                var drawing = body.Descendants(wp + "anchor").Single();
                drawing.Element(wp + "extent")!.SetAttributeValue("cy", 100 * 12700);
                var box = drawing.Descendants(W + "txbxContent").Single();
                var fraction = new XElement(m + "oMath", new XElement(m + "f",
                    new XElement(m + "num", new XElement(m + "r", new XElement(m + "t", "2"))),
                    new XElement(m + "den", new XElement(m + "r", new XElement(m + "t", "7")))));
                var caption = Paragraph("PUBLIC BOX CAPTION");
                box.ReplaceNodes(caption, new XElement(W + "p", fraction), Paragraph("PUBLIC BOX FOLLOWING"));

                if (owner == "body") return;
                var paragraph = drawing.Ancestors(W + "p").First();
                if (owner is "header" or "footer")
                {
                    var vertical = drawing.Element(wp + "positionV")!;
                    vertical.SetAttributeValue("relativeFrom", "page");
                    vertical.Element(wp + "posOffset")!.SetValue((owner == "header" ? 24 : 710) * 12700);
                    body.Element(W + "sectPr")!.AddFirst(new XElement(W + (owner + "Reference"),
                        new XAttribute(W + "type", "default"), new XAttribute(R + "id", partName)));
                    paragraph.Remove();
                    AddStoryPart(parts, partName, owner, new XElement(W + (owner == "header" ? "hdr" : "ftr"), paragraph));
                }
                else
                {
                    paragraph.AddBeforeSelf(new XElement(W + "p", new XElement(W + "r",
                        new XElement(W + (owner + "Reference"), new XAttribute(W + "id", 1)))));
                    paragraph.Remove();
                    AddStoryPart(parts, partName, owner + "s", new XElement(W + (owner + "s"),
                        new XElement(W + owner, new XAttribute(W + "id", 1), paragraph,
                            Enumerable.Range(1, 8).Select(index => Paragraph("Additional note line " + index)))));
                }
            }, path =>
            {
                var source = DocxTests.ReadDocx(path, mode);
                var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                    : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
                var diagnostics = new List<OoxPdfDiagnostic>();
                var page = new DocxRenderer(resolver, mode, geometry)
                    .RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single();
                DocxInlineCompositionTests.AssertSourceLabelsPaint(page, mode, ["PUBLIC BOX CAPTION", "PUBLIC BOX FOLLOWING"], label);

                var mathFonts = page.Fonts.Where(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal))
                    .Select(font => font.Font).ToHashSet(ReferenceEqualityComparer.Instance);
                var symbols = DocxNoteClippingTests.ReadPhysicalPaintFrames(page).SelectMany(frame =>
                    DocxCommentsTests.ReadEmbeddedGlyphTextShows(new PdfPage(page.Width, page.Height, frame.Block, page.Fonts))
                        .Where(show => mathFonts.Contains(show.Font)).Select(show => (Frame: frame, Show: show))).ToArray();
                TestAssert.Equal("27", string.Concat(symbols.Select(symbol => symbol.Show.Text)).Normalize(NormalizationForm.FormKC));
                double printedSize = symbols[0].Frame.Transform.M11 * symbols[0].Show.Size;
                if (mode == OoxPdfDocxMarkupMode.Final) finalSize = printedSize;
                else
                {
                    double scale = DocxRenderer.ResolveWordCompatiblePrintScale(source, DocxMarkupContext.FromMode(mode, geometry));
                    TestAssert.True(scale < 1d && Math.Abs(printedSize - finalSize * scale) < .02d,
                        "The floating equation scales once with its printed box in " + label);
                }
                foreach (var (frame, show) in symbols)
                {
                    var font = show.Font.Font;
                    double unit = show.Size / font.UnitsPerEm;
                    TestAssert.True(font.TryGetGlyphBounds(font.MapCodePoint(show.Text[0]), out var ink), label);
                    var mtx = frame.Transform;
                    double left = (show.X + ink.XMin * unit) * mtx.M11 + mtx.M31;
                    double right = (show.X + ink.XMax * unit) * mtx.M11 + mtx.M31;
                    double bottom = (show.Y + ink.YMin * unit) * mtx.M22 + mtx.M32;
                    double top = (show.Y + ink.YMax * unit) * mtx.M22 + mtx.M32;
                    TestAssert.True(left >= frame.Clip.X - .01d && right <= frame.Clip.X + frame.Clip.Width + .01d &&
                        bottom >= frame.Clip.Y - .01d && top <= frame.Clip.Y + frame.Clip.Height + .01d,
                        "Both fraction glyphs survive the box and story clips in " + label);
                }
                TestAssert.Equal(0, diagnostics.Count(item => item.Id == "DOCX_UNSUPPORTED_EQUATION"));
                TestAssert.Equal(owner == "body" ? "/word/document.xml" : "/word/" + partName + ".xml",
                    diagnostics.Single(item => item.Id == "DOCX_APPROXIMATED_EQUATION").PartName);
            });
        }
    }

    public static void DocxParagraphRelativeStaticBoxesFollowTheirSelectedStory()
    {
        string fixture = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases",
            "TableGridOrigins", "Containers", "floating-table-ordered.docx"));
        var resolver = new PortableRenderingTests.PinnedResolver();
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        foreach (string owner in new[] { "header", "footer" })
        foreach (var mode in Modes)
        {
            int offset = owner == "header" ? 15 : -62;
            string context = owner + "/" + mode;
            WithDocumentMutation(fixture, (parts, xml) =>
            {
                var body = xml.Descendants(W + "body").Single();
                var final = body.Element(W + "sectPr")!;
                var first = new XElement(final);
                first.AddFirst(new XElement(W + "type", new XAttribute(W + "val", "nextPage")));
                var anchor = body.Descendants(wp + "anchor").Single();
                anchor.Element(wp + "positionV")!.Element(wp + "posOffset")!.SetValue(offset * 12700);
                var box = anchor.Descendants(W + "txbxContent").Single();
                MoveBookmarkOutside(box.Descendants(W + "bookmarkStart").Single(),
                    box.Descendants(W + "bookmarkEnd").Single(), box.Element(W + "tbl")!);
                var drawingRun = anchor.Ancestors(W + "r").First();
                var nestedDrawing = new XElement(drawingRun);
                nestedDrawing.Descendants(W + "bookmarkStart").Remove();
                nestedDrawing.Descendants(W + "bookmarkEnd").Remove();
                nestedDrawing.Descendants(wp + "posOffset").Last().SetValue(100 * 12700);
                foreach (var text in nestedDrawing.Descendants(W + "t")) text.Value = "NESTED DRAWING LABEL";
                box.Add(new XElement(W + "p", nestedDrawing));
                var paragraph = Paragraph("STATIC DRAWING OWNER");
                paragraph.AddFirst(new XElement(W + "pPr",
                    new XElement(W + "spacing", new XAttribute(W + "before", "0"), new XAttribute(W + "after", "0")),
                    new XElement(W + "shd", new XAttribute(W + "fill", "DDEECC"))));
                paragraph.Add(new XElement(drawingRun));
                drawingRun.Ancestors(W + "p").First().Remove();

                XName root = W + (owner == "header" ? "hdr" : "ftr");
                string firstPart = "first-drawing-" + owner;
                string followingPart = "following-" + owner;
                first.AddFirst(new XElement(W + (owner + "Reference"), new XAttribute(W + "type", "first"),
                    new XAttribute(R + "id", firstPart)));
                first.Add(new XElement(W + "titlePg"));
                AddStoryPart(parts, firstPart, owner, new XElement(root, Paragraph("STATIC INTRO"), paragraph));
                final.AddFirst(new XElement(W + (owner + "Reference"), new XAttribute(W + "type", "default"),
                    new XAttribute(R + "id", followingPart)));
                AddStoryPart(parts, followingPart, owner, new XElement(root, Paragraph("FOLLOWING STATIC STORY")));
                final.AddBeforeSelf(Break(), Paragraph("FIRST SECTION CONTINUES"),
                    new XElement(W + "p", new XElement(W + "pPr", first)), Paragraph("FOLLOWING SECTION"));
            }, path =>
            {
                var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                    : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
                var document = DocxTests.ReadDocx(path, mode);
                var renderer = new DocxRenderer(resolver, mode, geometry);
                PdfPage[] pages = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
                TestAssert.Equal(3, pages.Length);
                DocxInlineCompositionTests.AssertSourceLabelsPaint(pages[0], mode,
                    ["BOX TABLE NORTH", "BOX TABLE SOUTH"], context);
                TestAssert.DoesNotContain("NESTED DRAWING LABEL", Text(pages[0]));
                TestAssert.Equal(1, pages[0].Annotations.Count(link => link.Destination is { PageIndex: 0 }));
                TestAssert.DoesNotContain("BOX TABLE NORTH", Text(pages[1]));
                TestAssert.DoesNotContain("BOX TABLE NORTH", Text(pages[2]));
                TestAssert.Contains("FIRST SECTION CONTINUES", Text(pages[1]));
                TestAssert.Contains("FOLLOWING STATIC STORY", Text(pages[2]));

                double scale = DocxRenderer.ResolveWordCompatiblePrintScale(document, DocxMarkupContext.FromMode(mode, geometry));
                var outline = DocxInlineCompositionTests.ReadFloatingOutline(pages[0], 60d * scale, 216d * scale, .02d).Single().Bounds;
                var fill = DocxParagraphShadingTests.ReadRectangles(pages[0].Content).Single(rect => rect.Color == "DDEECC");
                TestAssert.True(Math.Abs(outline[1] + outline[3] - fill.Y - fill.Height + offset * scale) < .003d,
                    "The floating outline must keep its authored offset from the printed owner: " + context);
            });
        }
    }

    public static void DocxBodyCellFloatingBoxesFollowTheirParagraphAndPage()
    {
        const string ownerLabel = "BODY CELL OWNER";
        const string north = "BOX TABLE NORTH";
        string fixture = TestFixtures.PublicCasePath("TableGridOrigins/Containers/floating-table-ordered.docx");
        var resolver = new PortableRenderingTests.PinnedResolver();
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;

        foreach (var mode in Modes)
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(resolver, mode, geometry);
            PdfPage first = Render(ownerFirst: true, adjacentHeight: 96).Single();
            PdfPage second = Render(ownerFirst: false, adjacentHeight: 96).Single();
            PdfPage[] split = Render(ownerFirst: false, adjacentHeight: 172);
            CheckTwoPageBox(split, 1);
            TestAssert.Contains("ADJACENT ROW LABEL", Text(split[0]));

            float originalY = CheckBox(first, first, 0);
            float shiftedY = CheckBox(second, second, 0);
            TestAssert.True(Math.Abs(originalY - shiftedY - 96d) < .01d,
                "Putting a 96-point row before the owning paragraph moves the box with it.");

            double earlyOffset = CheckFragment(ownerIndex: 1, pageIndex: 0);
            double lateOffset = CheckFragment(ownerIndex: 13, pageIndex: 1);
            double continuingOffset = CheckFragment(ownerIndex: 3, pageIndex: 0, lastOwnerLine: 14);
            TestAssert.True(Math.Abs(earlyOffset - lateOffset) < .01d,
                "The drawing keeps its offset from the owning paragraph across fragments of the same row.");
            TestAssert.True(Math.Abs(earlyOffset - continuingOffset) < .01d,
                "A paragraph that continues on the next page keeps its drawing with its first line.");

            foreach (var (reference, offset) in new[] { ("page", 40), ("margin", 16) })
            {
                PdfPage control = Render(ownerFirst: true, adjacentHeight: 96,
                    verticalReference: reference, verticalOffset: offset).Single();
                float origin = CheckBox(control, control, 0);
                float wholeRowOrigin = CheckTwoPageBox(Render(ownerFirst: false, adjacentHeight: 172,
                    verticalReference: reference, verticalOffset: offset), 1);
                float fragmentOrigin = CheckTwoPageBox(Render(ownerFirst: false, adjacentHeight: 0,
                    fragmentOwnerIndex: 13, verticalReference: reference, verticalOffset: offset), 1);
                TestAssert.True(Math.Abs(origin - wholeRowOrigin) < .01d && Math.Abs(origin - fragmentOrigin) < .01d,
                    $"The {reference} offset stays fixed when the owner moves between physical pages.");
            }

            double CheckFragment(int ownerIndex, int pageIndex, int? lastOwnerLine = null)
            {
                PdfPage[] fragments = Render(ownerFirst: false, adjacentHeight: 0, fragmentOwnerIndex: ownerIndex, lastOwnerLine: lastOwnerLine);
                float boxY = CheckTwoPageBox(fragments, pageIndex);
                TestAssert.Contains("ROW PARAGRAPH 00", Text(fragments[0]));
                TestAssert.Contains("ROW PARAGRAPH 16", Text(fragments[1]));
                if (lastOwnerLine is int line) TestAssert.Contains($"ROW PARAGRAPH {line:D2}", Text(fragments[1]));
                return boxY - PortableRenderingTests.ReadPaintedSourceLabel(fragments[pageIndex], ownerLabel)[0].Origin.Y;
            }

            float CheckTwoPageBox(PdfPage[] pages, int pageIndex)
            {
                TestAssert.Equal(2, pages.Length);
                string otherPageText = Text(pages[1 - pageIndex]);
                TestAssert.DoesNotContain(ownerLabel, otherPageText);
                TestAssert.DoesNotContain(north, otherPageText);
                TestAssert.DoesNotContain("BOX TABLE SOUTH", otherPageText);
                TestAssert.Contains(ownerLabel, Text(pages[pageIndex]));
                return CheckBox(pages[pageIndex], pages[0], pageIndex);
            }

            float CheckBox(PdfPage boxPage, PdfPage jumpPage, int pageIndex)
            {
                DocxInlineCompositionTests.AssertSourceLabelsPaint(boxPage, mode, [north, "BOX TABLE SOUTH"], "body cell");
                var target = jumpPage.Annotations.Single(link => link.Destination.HasValue).Destination!.Value;
                TestAssert.Equal(pageIndex, target.PageIndex);
                var ink = PortableRenderingTests.ReadPaintedSourceLabel(boxPage, north);
                TestAssert.True(target.Top > ink[0].Origin.Y && target.Top < ink[0].Origin.Y + 30d,
                    "The link reaches the painted row inside the floating box.");
                return ink[0].Origin.Y;
            }

            PdfPage[] Render(bool ownerFirst, int adjacentHeight, int? fragmentOwnerIndex = null, int? lastOwnerLine = null,
                string verticalReference = "paragraph", int verticalOffset = 16)
            {
                PdfPage[]? pages = null;
                WithDocumentMutation(fixture, (_, xml) =>
                {
                    var body = xml.Descendants(W + "body").Single();
                    var jump = body.Elements(W + "p").Single(p => p.Element(W + "hyperlink") is not null);
                    var anchor = body.Descendants(wp + "anchor").Single();
                    anchor.SetAttributeValue("layoutInCell", "0");
                    var position = anchor.Element(wp + "positionV")!;
                    position.SetAttributeValue("relativeFrom", verticalReference);
                    position.Element(wp + "posOffset")!.SetValue(verticalOffset * 12700);
                    var owner = Paragraph(ownerLabel);
                    owner.Add(new XElement(anchor.Ancestors(W + "r").First()));
                    var table = new XElement(W + "tbl",
                        new XElement(W + "tblPr", new XElement(W + "tblLayout", new XAttribute(W + "type", "fixed"))),
                        new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", "6000"))));
                    if (fragmentOwnerIndex is int ownerIndex)
                    {
                        var cell = Cell();
                        for (int index = 0; index < 17; index++)
                        {
                            if (index > ownerIndex && index <= lastOwnerLine)
                            {
                                owner.Add(new XElement(W + "r", new XElement(W + "br"), new XElement(W + "t", $"ROW PARAGRAPH {index:D2}")));
                                continue;
                            }
                            XElement paragraph = index == ownerIndex ? owner : Paragraph($"ROW PARAGRAPH {index:D2}");
                            paragraph.AddFirst(new XElement(W + "pPr", new XElement(W + "spacing",
                                new XAttribute(W + "before", "0"), new XAttribute(W + "after", "0"),
                                new XAttribute(W + "line", "400"), new XAttribute(W + "lineRule", "exact"))));
                            cell.Add(paragraph);
                        }
                        table.Add(new XElement(W + "tr", cell));
                    }
                    else
                    {
                        XElement owningRow = Row(owner, 96);
                        XElement adjacentRow = Row(Paragraph("ADJACENT ROW LABEL"), adjacentHeight);
                        table.Add(ownerFirst ? owningRow : adjacentRow, ownerFirst ? adjacentRow : owningRow);
                    }
                    body.ReplaceNodes(jump, table, new XElement(W + "sectPr",
                        new XElement(W + "pgSz", new XAttribute(W + "w", "12240"), new XAttribute(W + "h", "6000")),
                        new XElement(W + "pgMar", new XAttribute(W + "top", "480"), new XAttribute(W + "bottom", "480"),
                            new XAttribute(W + "left", "1440"), new XAttribute(W + "right", "1440"))));
                }, path => pages = renderer.RenderPagesAsync(DocxTests.ReadDocx(path, mode), null, default)
                    .ToBlockingEnumerable().ToArray());
                return TestAssert.NotNull(pages);
            }

            static XElement Row(XElement paragraph, int height) => new(W + "tr",
                new XElement(W + "trPr", new XElement(W + "cantSplit"),
                    new XElement(W + "trHeight", new XAttribute(W + "val", height * 20), new XAttribute(W + "hRule", "exact"))),
                Cell(paragraph));

            static XElement Cell(params XElement[] paragraphs) => new(W + "tc", new XElement(W + "tcPr",
                new XElement(W + "tcW", new XAttribute(W + "w", "6000"), new XAttribute(W + "type", "dxa"))), paragraphs);
        }
    }

    public static void DocxStaticCellFloatingBoxesFollowTheirParagraphAndClip()
    {
        string fixture = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases",
            "TableGridOrigins", "Containers", "floating-table-ordered.docx"));
        var resolver = new PortableRenderingTests.PinnedResolver();
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        foreach (var (story, height, exact, wrap, nestedAnchor) in new[]
        {
            ("header", 0, false, false, false), ("footer", 0, false, false, false),
            ("header", 2400, false, true, false), ("header", 300, true, true, false),
            ("header", 2400, false, true, true), ("footer", 2400, false, true, true)
        })
        foreach (var mode in Modes)
        {
            int offset = nestedAnchor ? 22 : story == "footer" ? -62 : 30;
            string context = $"{story}/{height}/{mode}, nested anchor = {nestedAnchor}";
            WithDocumentMutation(fixture, (parts, xml) =>
            {
                var body = xml.Descendants(W + "body").Single();
                var anchor = body.Descendants(wp + "anchor").Single();
                anchor.Element(wp + "positionV")!.Element(wp + "posOffset")!.SetValue(offset * 12700);
                if (wrap) anchor.Element(wp + "wrapNone")!.ReplaceWith(new XElement(wp + "wrapSquare", new XAttribute("wrapText", "bothSides")));
                var box = anchor.Descendants(W + "txbxContent").Single();
                var boxTable = box.Element(W + "tbl")!;
                MoveBookmarkOutside(box.Descendants(W + "bookmarkStart").Single(),
                    box.Descendants(W + "bookmarkEnd").Single(), boxTable);
                var target = boxTable.Element(W + "tr")!.Element(W + "tc")!;
                var targetProperties = target.Element(W + "tcPr");
                if (targetProperties is null) target.AddFirst(targetProperties = new XElement(W + "tcPr"));
                targetProperties.Element(W + "shd")?.Remove();
                targetProperties.Add(new XElement(W + "shd", new XAttribute(W + "fill", "CC9944")));

                var paragraph = nestedAnchor ? new XElement(W + "p") : Paragraph("STATIC CELL OWNER");
                paragraph.AddFirst(new XElement(W + "pPr",
                    new XElement(W + "spacing", new XAttribute(W + "before", "0"), new XAttribute(W + "after", "0"))));
                paragraph.Add(new XElement(anchor.Ancestors(W + "r").First()));
                anchor.Ancestors(W + "p").First().Remove();
                var cell = new XElement(W + "tc", new XElement(W + "tcPr",
                    new XElement(W + "tcW", new XAttribute(W + "w", "6000"), new XAttribute(W + "type", "dxa"))), paragraph);
                if (!exact) paragraph.AddBeforeSelf(Paragraph("EARLIER CELL PARAGRAPH"));
                if (nestedAnchor)
                {
                    var child = Paragraph("NESTED CELL CONTENT");
                    child.AddFirst(new XElement(W + "pPr",
                        new XElement(W + "jc", new XAttribute(W + "val", "center"))));
                    paragraph.AddBeforeSelf(new XElement(W + "tbl", new XElement(W + "tblPr"),
                        new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", "4800"))),
                        new XElement(W + "tr", new XElement(W + "tc", child))));
                }
                var row = new XElement(W + "tr", cell);
                if (height != 0) row.AddFirst(new XElement(W + "trPr", new XElement(W + "trHeight",
                    new XAttribute(W + "val", height), new XAttribute(W + "hRule", exact ? "exact" : "atLeast"))));
                var table = new XElement(W + "tbl", new XElement(W + "tblPr"),
                    new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", "6000"))), row);
                string name = "cell-anchor-" + story;
                body.Element(W + "sectPr")!.AddFirst(new XElement(W + (story + "Reference"),
                    new XAttribute(W + "type", "default"), new XAttribute(R + "id", name)));
                AddStoryPart(parts, name, story, new XElement(W + (story == "header" ? "hdr" : "ftr"), table));
            }, path =>
            {
                var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                    : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
                var document = DocxTests.ReadDocx(path, mode);
                var page = new DocxRenderer(resolver, mode, geometry)
                    .RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
                if (!exact)
                {
                    DocxInlineCompositionTests.AssertSourceLabelsPaint(page, mode,
                        nestedAnchor ? ["BOX TABLE NORTH", "BOX TABLE SOUTH"]
                            : ["BOX TABLE NORTH", "BOX TABLE SOUTH", "STATIC CELL OWNER"], context);
                    var target = DocxParagraphShadingTests.ReadRectangles(page.Content).Single(rect => rect.Color == "CC9944");
                    TestAssert.True(page.Annotations.Any(link => link.Destination is { PageIndex: 0, Left: double x, Top: double y } &&
                        Math.Abs(x - target.X) < .002d && Math.Abs(y - target.Y - target.Height) < .002d),
                        "The link reaches the painted row of the cell-owned box: " + context);
                }
                else
                {
                    TestAssert.Equal(0, page.Annotations.Count(link => link.Destination is not null));
                    double scale = DocxRenderer.ResolveWordCompatiblePrintScale(document, DocxMarkupContext.FromMode(mode, geometry));
                    var (bounds, clip) = DocxInlineCompositionTests.ReadFloatingOutline(page, 60d * scale, 216d * scale, .02d).Single();
                    TestAssert.True(clip.Height <= 15d * scale + .01d && bounds[1] + bounds[3] < clip.Y,
                        "The exact-height cell clips the entire drawing below its viewport: " + context);
                }
            });
        }
    }

    public static void DocxStaticCellFloatingBoxLinksKeepVisibleFragments()
    {
        const string label = "PUBLIC LINK";
        const string suffix = "Neighboring text";
        const string uri = "https://example.invalid/visible-cell-box";
        const string name = "floating-cell-link-header";
        string fixture = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases",
            "TableGridOrigins", "Containers", "floating-table-ordered.docx"));
        var resolver = new PortableRenderingTests.PinnedResolver();
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace relationships = "http://schemas.openxmlformats.org/package/2006/relationships";

        foreach (var mode in Modes)
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(resolver, mode, geometry);
            PdfPage fitting = Render(300, 85);
            var fittingLabel = PortableRenderingTests.ReadPaintedSourceLabel(fitting, label);
            var fittingSuffix = PortableRenderingTests.ReadPaintedSourceLabel(fitting, suffix);
            TestAssert.Equal(1, fitting.Annotations.Count(link => link.Uri == uri));

            PdfPage narrow = Render(102, 85);
            var narrowLabel = PortableRenderingTests.ReadPaintedSourceLabel(narrow, label);
            TestAssert.True(fittingLabel.SequenceEqual(narrowLabel), "The link's glyphs keep their ink and positions in the narrow cell.");
            PdfRectangle clip = ReadLabelClip(narrow);
            TestAssert.True(fittingSuffix.Max(glyph => glyph.Ink.X + glyph.Ink.Width) > clip.X + clip.Width,
                "The neighboring unlinked prose crosses the narrow cell clip.");
            var link = narrow.Annotations.SingleOrDefault(annotation => annotation.Uri == uri);
            TestAssert.True(link.Uri == uri, "The cell's clip must not remove a hyperlink over fully visible text.");
            TestAssert.True(link.X >= clip.X - .002d && link.Y >= clip.Y - .002d &&
                link.X + link.Width <= clip.X + clip.Width + .002d && link.Y + link.Height <= clip.Y + clip.Height + .002d,
                "The restored hyperlink stays inside the printed viewport.");

            PdfPage shortCell = Render(300, 36);
            TestAssert.True(ReadLabelClip(shortCell).Y > fittingLabel.Max(glyph => glyph.Ink.Y + glyph.Ink.Height),
                "The short cell clips all of the linked ink.");
            TestAssert.Equal(0, shortCell.Annotations.Count(annotation => annotation.Uri == uri));

            PdfPage merged = Render(300, 85, merge: true);
            var mergedLabel = PortableRenderingTests.ReadPaintedSourceLabel(merged, label);
            var mergedSuffix = PortableRenderingTests.ReadPaintedSourceLabel(merged, suffix);
            TestAssert.Equal(fittingLabel.Count, mergedLabel.Count);
            TestAssert.Equal(fittingSuffix.Count, mergedSuffix.Count);
            var mergedLink = merged.Annotations.Single(annotation => annotation.Uri == uri);
            TestAssert.True(mergedLabel.All(glyph => glyph.Ink.X >= mergedLink.X - .002d &&
                glyph.Ink.Y >= mergedLink.Y - .002d &&
                glyph.Ink.X + glyph.Ink.Width <= mergedLink.X + mergedLink.Width + .002d &&
                glyph.Ink.Y + glyph.Ink.Height <= mergedLink.Y + mergedLink.Height + .002d),
                "The restored link covers its visible label inside the merged cell.");
            if (mode == OoxPdfDocxMarkupMode.Final)
            {
                TestAssert.True(fittingLabel.SequenceEqual(mergedLabel) && fittingSuffix.SequenceEqual(mergedSuffix),
                    "Final keeps the ordinary-cell printed glyph geometry.");
                TestAssert.Equal(fitting.Annotations.Single(annotation => annotation.Uri == uri), mergedLink);
                TestAssert.Equal(ReadLabelClip(fitting), ReadLabelClip(merged));
            }

            PdfPage shortMerge = Render(300, 36, merge: true);
            TestAssert.True(ReadLabelClip(shortMerge).Y > mergedLabel.Max(glyph => glyph.Ink.Y + glyph.Ink.Height),
                "The short merge clips the linked ink.");
            TestAssert.Equal(0, shortMerge.Annotations.Count(annotation => annotation.Uri == uri));

            PdfPage Render(int width, int height, bool merge = false)
            {
                PdfPage? result = null;
                WithDocumentMutation(fixture, (parts, document) =>
                {
                    var anchor = document.Descendants(wp + "anchor").Single();
                    anchor.SetAttributeValue("layoutInCell", "1");
                    anchor.Element(wp + "positionV")!.Element(wp + "posOffset")!.SetValue(30 * 12700);
                    anchor.Element(wp + "wrapNone")!.ReplaceWith(new XElement(wp + "wrapSquare", new XAttribute("wrapText", "bothSides")));
                    anchor.Descendants(W + "txbxContent").Single().ReplaceNodes(
                        new XElement(W + "p",
                            new XElement(W + "pPr", new XElement(W + "spacing", new XAttribute(W + "before", "0"),
                                new XAttribute(W + "after", "0"), new XAttribute(W + "line", "300"), new XAttribute(W + "lineRule", "exact"))),
                            new XElement(W + "hyperlink", new XAttribute(R + "id", "box-uri"),
                                new XElement(W + "r", new XElement(W + "rPr", new XElement(W + "sz", new XAttribute(W + "val", "24"))),
                                    new XElement(W + "t", label))),
                            new XElement(W + "r", new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), " " + suffix))));

                    var owner = Paragraph("CELL OWNER");
                    owner.AddFirst(new XElement(W + "pPr", new XElement(W + "spacing",
                        new XAttribute(W + "before", "0"), new XAttribute(W + "after", "0"))));
                    owner.Add(new XElement(anchor.Ancestors(W + "r").First()));
                    anchor.Ancestors(W + "p").First().Remove();
                    int cellWidth = width * 20;
                    int rowCount = merge ? 3 : 1;
                    int rowHeight = height * 20 / rowCount;
                    var rows = Enumerable.Range(0, rowCount).Select(row => new XElement(W + "tr",
                        new XElement(W + "trPr", new XElement(W + "trHeight",
                            new XAttribute(W + "val", row == rowCount - 1 ? height * 20 - row * rowHeight : rowHeight),
                            new XAttribute(W + "hRule", "exact"))),
                        new XElement(W + "tc", new XElement(W + "tcPr",
                            new XElement(W + "tcW", new XAttribute(W + "w", cellWidth), new XAttribute(W + "type", "dxa")),
                            merge ? new XElement(W + "vMerge", row == 0 ? new XAttribute(W + "val", "restart") : null) : null),
                            row == 0 ? owner : new XElement(W + "p"))));
                    var table = new XElement(W + "tbl",
                        new XElement(W + "tblPr", new XElement(W + "tblLayout", new XAttribute(W + "type", "fixed"))),
                        new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", cellWidth))),
                        rows);
                    document.Descendants(W + "sectPr").Single().AddFirst(new XElement(W + "headerReference",
                        new XAttribute(W + "type", "default"), new XAttribute(R + "id", name)));
                    AddStoryPart(parts, name, "header", new XElement(W + "hdr", table));
                    parts[$"word/_rels/{name}.xml.rels"] = Encoding.UTF8.GetBytes(new XElement(relationships + "Relationships",
                        new XElement(relationships + "Relationship", new XAttribute("Id", "box-uri"),
                            new XAttribute("Type", R.NamespaceName + "/hyperlink"), new XAttribute("Target", uri),
                            new XAttribute("TargetMode", "External"))).ToString());
                }, path => result = renderer.RenderPagesAsync(DocxTests.ReadDocx(path, mode), null, default).ToBlockingEnumerable().Single());
                return result ?? throw new InvalidOperationException("The header fixture must render one page.");
            }
        }

        static PdfRectangle ReadLabelClip(PdfPage page) => DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
            .Single(frame => DocxCommentsTests.ReadEmbeddedGlyphTextShows(new PdfPage(page.Width, page.Height, frame.Block, page.Fonts))
                .Any(show => show.Text.Trim() == label)).Clip;
    }

    public static void DocxBoxedPicturesLinkWithinTheirPaintedViewports()
    {
        const string uri = "https://example.invalid/boxed-picture";
        const int emuPerPoint = 12700;
        string fixture = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases",
            "InlineBoxMath", "inline-box-mixed-source-report.docx"));
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        foreach (var mode in Modes)
        {
            CheckBox(false, false, 72d, mode, clipped: false);
            CheckBox(false, true, 72d, mode, clipped: false);
            double partialHeight = CheckBox(true, false, 72d, mode, clipped: false);
            CheckBox(true, false, partialHeight, mode, clipped: true);
        }

        double CheckBox(bool floating, bool cell, double height, OoxPdfDocxMarkupMode mode, bool clipped)
        {
            double partialHeight = 0d;
            string context = $"floating={floating}, cell={cell}, height={height:F3}, {mode}";
            WithDocumentMutation(fixture, (parts, xml) =>
            {
                var body = xml.Descendants(W + "body").Single();
                var box = body.Descendants(W + "txbxContent").Single();
                var inner = box.Descendants(wp + "inline").Single(drawing => drawing.Descendants(a + "blip").Any());
                var props = inner.Element(wp + "docPr");
                if (props is null)
                {
                    props = new XElement(wp + "docPr", new XAttribute("id", "9101"), new XAttribute("name", "Public linked picture"));
                    inner.Element(wp + "extent")!.AddAfterSelf(props);
                }
                props.Add(new XElement(a + "hlinkClick", new XAttribute(R + "id", "rIdPublicBoxPicture")));
                var relationships = XDocument.Parse(Encoding.UTF8.GetString(parts["word/_rels/document.xml.rels"]));
                relationships.Root!.Add(new XElement(relationships.Root.Name.Namespace + "Relationship",
                    new XAttribute("Id", "rIdPublicBoxPicture"), new XAttribute("Type", R.NamespaceName + "/hyperlink"),
                    new XAttribute("Target", uri), new XAttribute("TargetMode", "External")));
                parts["word/_rels/document.xml.rels"] = Encoding.UTF8.GetBytes(relationships.ToString());

                var outer = box.Ancestors(wp + "inline").First();
                var extent = outer.Element(wp + "extent")!;
                extent.SetAttributeValue("cy", (long)Math.Round(height * emuPerPoint));
                if (floating)
                {
                    outer.Name = wp + "anchor";
                    outer.SetAttributeValue("simplePos", "0");
                    outer.SetAttributeValue("relativeHeight", "1");
                    outer.SetAttributeValue("layoutInCell", "1");
                    outer.AddFirst(new XElement(wp + "simplePos", new XAttribute("x", "0"), new XAttribute("y", "0")),
                        Position("H", 80), Position("V", 155));
                    extent.AddAfterSelf(new XElement(wp + "wrapNone"));
                }
                if (cell)
                {
                    var owner = outer.Ancestors(W + "p").First();
                    owner.ReplaceWith(new XElement(W + "tbl", new XElement(W + "tblPr"),
                        new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", "9000"))),
                        new XElement(W + "tr", new XElement(W + "tc", new XElement(owner)))));
                }

                var comment = Paragraph("PUBLIC PICTURE REVIEW");
                comment.AddFirst(new XElement(W + "commentRangeStart", new XAttribute(W + "id", "7")));
                comment.Add(new XElement(W + "commentRangeEnd", new XAttribute(W + "id", "7")),
                    new XElement(W + "r", new XElement(W + "commentReference", new XAttribute(W + "id", "7"))));
                body.Element(W + "sectPr")!.AddBeforeSelf(comment);
                const string commentsPart = "word/comments.xml";
                var comments = XDocument.Parse(Encoding.UTF8.GetString(parts[commentsPart]));
                comments.Root!.Add(new XElement(W + "comment", new XAttribute(W + "id", "7"),
                    new XAttribute(W + "author", "Public"), Paragraph("REVIEW COMMENT")));
                parts[commentsPart] = Encoding.UTF8.GetBytes(comments.ToString());

                XElement Position(string axis, int offset) => new(wp + "position" + axis, new XAttribute("relativeFrom", "page"),
                    new XElement(wp + "posOffset", offset * emuPerPoint));
            }, path =>
            {
                var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                    : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
                var source = DocxTests.ReadDocx(path, mode);
                TestAssert.True(DocxBlockTraversal.EnumerateResourceImages(source, default).Any(image => image.ClickTarget == uri),
                    "The reader retained the authored picture target.");
                double scale = DocxRenderer.ResolveWordCompatiblePrintScale(source, DocxMarkupContext.FromMode(mode, geometry));
                if (mode == OoxPdfDocxMarkupMode.AllMarkup)
                    TestAssert.True(scale < 1d, "The Review control has a printed markup scale: " + context);
                var page = new DocxRenderer(resolver, mode, geometry)
                    .RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
                string imagePaint = "/" + page.Images.Single().ResourceName + " Do";
                var paint = DocxNoteClippingTests.ReadPhysicalPaintFrames(page).Single(frame => frame.Block == imagePaint);
                var frame = new PdfRectangle(paint.Transform.M31, paint.Transform.M32, paint.Transform.M11, paint.Transform.M22);
                var links = page.Annotations.Where(link => link.Uri == uri).ToArray();
                if (!clipped)
                {
                    TestAssert.True(frame.X >= paint.Clip.X - .002d && frame.Y >= paint.Clip.Y - .002d &&
                        frame.X + frame.Width <= paint.Clip.X + paint.Clip.Width + .002d &&
                        frame.Y + frame.Height <= paint.Clip.Y + paint.Clip.Height + .002d,
                        "The complete picture is inside the active PDF clip: " + context);
                    TestAssert.True(links.Length == 1, "The complete boxed picture has one URI annotation: " + context);
                    var link = links[0];
                    TestAssert.True(Math.Abs(link.X - frame.X) < .002d && Math.Abs(link.Y - frame.Y) < .002d &&
                        Math.Abs(link.Width - frame.Width) < .002d && Math.Abs(link.Height - frame.Height) < .002d,
                        "The link rectangle matches the emitted image placement: " + context);
                    if (floating)
                    {
                        // Set the authored bottom edge through the picture's center.
                        // The tall control includes supported equation line heights.
                        partialHeight = height - (frame.Y + frame.Height / 2d - paint.Clip.Y) / scale;
                        TestAssert.True(partialHeight > 0d && partialHeight < height, context);
                    }
                }
                else
                {
                    TestAssert.True(frame.Y < paint.Clip.Y - .002d && frame.Y + frame.Height > paint.Clip.Y,
                        "The short box clips part of the picture: " + context);
                    TestAssert.Equal(0, links.Length);
                }
            });
            return partialHeight;
        }
    }

    public static void DocxRotatedStoryPictureLinksFollowPaintedViewports()
    {
        const string uri = "https://example.invalid/rotated-story-picture";
        const int size = 18 * 12700;
        string fixture = DocxGlyphlessAnchorTests.CreateDocument();
        var resolver = new PortableRenderingTests.PinnedResolver();
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        foreach (var (owner, clipped, floating) in new[]
        {
            ("header", false, false), ("footer", false, false), ("footnote", false, false), ("endnote", false, false),
            ("header", true, false), ("footnote", true, false),
            ("footnote", false, true), ("endnote", false, true), ("footnote", true, true)
        })
        foreach (var mode in Modes)
        {
            int horizontalOffset = clipped ? 453 : 275;
            string context = $"{owner}, clipped={clipped}, floating={floating}, {mode}";
            WithDocumentMutation(fixture, (parts, document) =>
            {
                var body = document.Descendants(W + "body").Single();
                var section = body.Element(W + "sectPr")!;
                var graphic = new XElement(body.Descendants(a + "graphic").Single());
                graphic.Descendants(pic + "pic").Single().Add(new XElement(pic + "spPr", new XElement(a + "xfrm",
                    new XAttribute("rot", 90 * 60000),
                    new XElement(a + "off", new XAttribute("x", 0), new XAttribute("y", 0)),
                    new XElement(a + "ext", new XAttribute("cx", size), new XAttribute("cy", size)))));
                var drawing = new XElement(wp + (floating ? "anchor" : "inline"),
                    new XElement(wp + "extent", new XAttribute("cx", size), new XAttribute("cy", size)),
                    new XElement(wp + "docPr", new XAttribute("id", 1), new XAttribute("name", "Linked story picture"),
                        new XElement(a + "hlinkClick", new XAttribute(R + "id", "rIdPictureLink"))), graphic);
                if (floating)
                {
                    drawing.SetAttributeValue("behindDoc", "0");
                    drawing.AddFirst(new XElement(wp + "positionH", new XAttribute("relativeFrom", "margin"),
                            new XElement(wp + "posOffset", horizontalOffset * 12700)),
                        new XElement(wp + "positionV", new XAttribute("relativeFrom", "paragraph"),
                            new XElement(wp + "posOffset", 10 * 12700)));
                    drawing.Element(wp + "extent")!.AddAfterSelf(new XElement(wp + "wrapNone"));
                }
                var paragraph = Paragraph("Story picture");
                paragraph.AddFirst(
                    new XElement(W + "pPr", new XElement(W + "spacing",
                        new XAttribute(W + "line", clipped && !floating ? 300 : 960),
                        new XAttribute(W + "lineRule", clipped && !floating ? "exact" : "atLeast"))),
                    new XElement(W + "r", new XElement(W + "drawing", drawing)));
                var anchor = Paragraph("PUBLIC REVIEW ANCHOR");
                anchor.AddFirst(new XElement(W + "commentRangeStart", new XAttribute(W + "id", 7)));
                anchor.Add(new XElement(W + "commentRangeEnd", new XAttribute(W + "id", 7)),
                    new XElement(W + "r", new XElement(W + "commentReference", new XAttribute(W + "id", 7))));
                body.Element(W + "p")!.ReplaceWith(anchor);
                AddStoryPart(parts, "picture-review-comments", "comments", new XElement(W + "comments",
                    new XElement(W + "comment", new XAttribute(W + "id", 7), new XAttribute(W + "author", "Public"),
                        Paragraph("REVIEW COMMENT"))));

                string name = "rotated-picture-" + owner;
                if (owner is "header" or "footer")
                {
                    section.AddFirst(new XElement(W + (owner + "Reference"),
                        new XAttribute(W + "type", "default"), new XAttribute(R + "id", name)));
                    AddStoryPart(parts, name, owner, new XElement(W + (owner == "header" ? "hdr" : "ftr"), paragraph));
                }
                else
                {
                    anchor.Add(new XElement(W + "r", new XElement(W + (owner + "Reference"), new XAttribute(W + "id", 1))));
                    AddStoryPart(parts, name, owner + "s", new XElement(W + (owner + "s"),
                        new XElement(W + owner, new XAttribute(W + "id", 1), paragraph)));
                }
                var relationships = XDocument.Parse(Encoding.UTF8.GetString(parts["word/_rels/document.xml.rels"]));
                XNamespace relationshipsNamespace = relationships.Root!.Name.Namespace;
                var image = relationships.Root.Elements().Single(element => (string?)element.Attribute("Id") == "rIdImage1");
                var storyRelationships = new XElement(relationshipsNamespace + "Relationships", new XElement(image),
                    new XElement(relationshipsNamespace + "Relationship",
                        new XAttribute("Id", "rIdPictureLink"), new XAttribute("Type", R.NamespaceName + "/hyperlink"),
                        new XAttribute("Target", uri), new XAttribute("TargetMode", "External")));
                parts[$"word/_rels/{name}.xml.rels"] = Encoding.UTF8.GetBytes(storyRelationships.ToString());
            }, path =>
            {
                var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                    : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
                var source = DocxTests.ReadDocx(path, mode);
                double scale = DocxRenderer.ResolveWordCompatiblePrintScale(source, DocxMarkupContext.FromMode(mode, geometry));
                if (mode == OoxPdfDocxMarkupMode.AllMarkup)
                    TestAssert.True(scale < 1d, "The Review control uses the printed markup scale: " + context);
                var page = new DocxRenderer(resolver, mode, geometry)
                    .RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
                TestAssert.True(page.Images.Count == 1, "The selected story paints one picture: " + context);
                string imagePaint = "/" + page.Images[0].ResourceName + " Do";
                var paint = DocxNoteClippingTests.ReadPhysicalPaintFrames(page).Single(frame => frame.Block == imagePaint);
                var m = paint.Transform;
                TestAssert.True(m.M12 < -8d && m.M21 > 8d && Math.Abs(m.M11) < .002d && Math.Abs(m.M22) < .002d,
                    "The picture paints with the authored quarter-turn: " + context);
                var bounds = new PdfRectangle(m.M31, m.M32 + m.M12, m.M21, -m.M12);
                if (floating)
                {
                    TestAssert.True(Math.Abs(bounds.X - (72d + horizontalOffset) * scale) < .003d &&
                        Math.Abs(bounds.Width - 18d * scale) < .003d && Math.Abs(bounds.Height - 18d * scale) < .003d,
                        "The margin-relative picture position and extent use the printed note frame: " + context);
                    TestAssert.True(bounds.X < paint.Clip.X + paint.Clip.Width &&
                        bounds.Y + bounds.Height > paint.Clip.Y && bounds.Y < paint.Clip.Y + paint.Clip.Height,
                        "The note retains visible picture area, including the clipped control: " + context);
                    TestAssert.Contains("Story picture", Text(page));
                }
                bool contained = paint.Clip.X <= bounds.X + .002d && paint.Clip.Y <= bounds.Y + .002d &&
                    paint.Clip.X + paint.Clip.Width >= bounds.X + bounds.Width - .002d &&
                    paint.Clip.Y + paint.Clip.Height >= bounds.Y + bounds.Height - .002d;
                TestAssert.True(contained != clipped && paint.Clip.Width > 0d && paint.Clip.Height > 0d,
                    "The picture is fully visible or retains partial ink as authored: " + context);
                var links = page.Annotations.Where(link => link.Uri == uri).ToArray();
                TestAssert.True(links.Length == (clipped ? 0 : 1), "The story picture has the expected URI count: " + context);
                if (!clipped)
                {
                    var link = links[0];
                    TestAssert.True(Math.Abs(link.X - bounds.X) < .002d && Math.Abs(link.Y - bounds.Y) < .002d &&
                        Math.Abs(link.Width - bounds.Width) < .002d && Math.Abs(link.Height - bounds.Height) < .002d,
                        "The URI rectangle matches the rotated painted bounds: " + context);
                }
            });
        }
    }

    private static void CheckFloatingBoxTableRangeBookmarks(string[] owners)
    {
        string fixture = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases",
            "TableGridOrigins", "Containers", "floating-table-ordered.docx"));
        var resolver = new PortableRenderingTests.PinnedResolver();
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        foreach (string owner in owners)
        foreach (var mode in Modes)
        {
            string context = owner + "/" + mode;
            WithDocumentMutation(fixture, (parts, xml) =>
            {
                var body = xml.Descendants(W + "body").Single();
                var box = body.Descendants(W + "txbxContent").Single();
                var table = box.Element(W + "tbl")!;
                MoveBookmarkOutside(box.Descendants(W + "bookmarkStart").Single(),
                    box.Descendants(W + "bookmarkEnd").Single(), table);
                var firstCell = table.Element(W + "tr")!.Element(W + "tc")!;
                if (firstCell.Element(W + "tcPr") is null) firstCell.AddFirst(new XElement(W + "tcPr"));
                var properties = firstCell.Element(W + "tcPr")!;
                properties.Element(W + "shd")?.Remove();
                properties.Add(new XElement(W + "shd", new XAttribute(W + "fill", "CC9944")));
                if (owner == "body") return;

                var anchor = box.Ancestors(wp + "anchor").Single();
                var paragraph = anchor.Ancestors(W + "p").First();
                string name = "bookmark-floating-" + owner;
                if (owner is "header" or "footer")
                {
                    var position = anchor.Element(wp + "positionV")!;
                    position.SetAttributeValue("relativeFrom", "page");
                    position.Element(wp + "posOffset")!.SetValue((owner == "header" ? 30 : 700) * 12700);
                    body.Element(W + "sectPr")!.AddFirst(new XElement(W + (owner + "Reference"),
                        new XAttribute(W + "type", "default"), new XAttribute(R + "id", name)));
                    paragraph.Remove();
                    AddStoryPart(parts, name, owner, new XElement(W + (owner == "header" ? "hdr" : "ftr"), paragraph));
                }
                else
                {
                    paragraph.AddBeforeSelf(new XElement(W + "p", new XElement(W + "r",
                        new XElement(W + (owner + "Reference"), new XAttribute(W + "id", "1")))));
                    paragraph.Remove();
                    AddStoryPart(parts, name, owner + "s", new XElement(W + (owner + "s"),
                        new XElement(W + owner, new XAttribute(W + "id", "1"), paragraph,
                            Enumerable.Range(1, 11).Select(index => Paragraph("Additional related story line " + index)))));
                }
            }, path =>
            {
                var renderer = new DocxRenderer(resolver, mode, mode == OoxPdfDocxMarkupMode.Final
                    ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
                var page = renderer.RenderPagesAsync(DocxTests.ReadDocx(path, mode), null, default).ToBlockingEnumerable().Single();
                DocxInlineCompositionTests.AssertSourceLabelsPaint(page, mode, ["BOX TABLE NORTH", "BOX TABLE SOUTH"], context);
                var fill = DocxParagraphShadingTests.ReadRectangles(page.Content).Single(rect => rect.Color == "CC9944");
                TestAssert.True(page.Annotations.Any(link => link.Destination is { PageIndex: 0, Left: double x, Top: double y } &&
                    Math.Abs(x - fill.X) < .001d && Math.Abs(y - fill.Y - fill.Height) < .001d),
                    "The range link must reach the painted first-row corner: " + context);
            });
        }
    }

    private static PdfPage[] RenderTarget(string container, bool blockMarkers, OoxPdfDocxMarkupMode mode, bool tableTarget = false)
    {
        PdfPage[] pages = [];
        WithMutation("bookmark-before", (parts, xml) =>
        {
            XElement target = BookmarkSource(xml).Target;
            XElement section = target.ElementsAfterSelf(W + "sectPr").Single();
            if (tableTarget) AddReviewComment(parts, target.Parent!.Elements(W + "p").First());
            var content = new XElement(target);
            var start = content.Element(W + "bookmarkStart")!;
            var end = content.Element(W + "bookmarkEnd")!;
            if (tableTarget)
            {
                content = Table(content);
                content.Descendants(W + "tc").Single().AddFirst(new XElement(W + "tcPr",
                    new XElement(W + "shd", new XAttribute(W + "fill", "CC9944"))));
            }
            switch (container)
            {
                case "nested-cell":
                    target.ReplaceWith(Table(tableTarget ? content : Table(content), Paragraph(string.Empty)));
                    break;
                case "header":
                case "footer":
                {
                    var part = new XElement(W + (container == "header" ? "hdr" : "ftr"), content);
                    section.Elements(W + (container + "Reference")).Remove();
                    section.Element(W + "titlePg")?.Remove();
                    string name = "bookmark-" + container;
                    section.AddFirst(new XElement(W + (container + "Reference"),
                        new XAttribute(W + "type", "default"), new XAttribute(R + "id", name)));
                    target.ReplaceWith(Paragraph("SECOND PAGE"));
                    if (blockMarkers) MoveBookmarkOutside(start, end, content);
                    AddStoryPart(parts, name, container, part);
                    return;
                }
                case "footnote":
                case "endnote":
                {
                    target.ReplaceWith(new XElement(W + "p", new XElement(W + "r",
                        new XElement(W + (container + "Reference"), new XAttribute(W + "id", "1")))));
                    var note = new XElement(W + container, new XAttribute(W + "id", "1"), content);
                    if (blockMarkers) MoveBookmarkOutside(start, end, content);
                    AddStoryPart(parts, "bookmark-" + container, container + "s", new XElement(W + (container + "s"), note));
                    return;
                }
            }

            if (blockMarkers) MoveBookmarkOutside(start, end, content);
        }, path => pages = Render(path, mode));
        return pages;

        static XElement Table(params XElement[] content) => new(W + "tbl",
            new XElement(W + "tblPr"),
            new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", "4800"))),
            new XElement(W + "tr", new XElement(W + "tc", content)));

        static void AddReviewComment(Dictionary<string, byte[]> parts, XElement first)
        {
            XElement anchor = Paragraph("COMMENT ANCHOR");
            anchor.AddFirst(new XElement(W + "commentRangeStart", new XAttribute(W + "id", "7")));
            anchor.Add(new XElement(W + "commentRangeEnd", new XAttribute(W + "id", "7")),
                new XElement(W + "r", new XElement(W + "commentReference", new XAttribute(W + "id", "7"))));
            first.AddAfterSelf(anchor);
            AddStoryPart(parts, "bookmark-comment", "comments", new XElement(W + "comments",
                new XElement(W + "comment", new XAttribute(W + "id", "7"), new XAttribute(W + "author", "Public"),
                    Paragraph("REVIEW COMMENT"))));
        }
    }

    public static void DocxBodyBookmarksRespectClosedRevisionBoundaries()
    {
        WithMutation("bookmark-before", (_, xml) => {
            (XElement start, XElement end, XElement target) = BookmarkSource(xml);
            MoveBookmarkOutside(start, end, target);
            end.SetAttributeValue(W + "id", "00");
            var insertion = new XElement(W + "ins", new XAttribute(W + "id", "90"), new XAttribute(W + "author", "Public"));
            target.AddBeforeSelf(insertion);
            target.Remove();
            insertion.Add(target);
            end.AddAfterSelf(Paragraph("FOLLOWING PARAGRAPH"));
        }, path => {
            var final = Render(path, OoxPdfDocxMarkupMode.Final);
            TestAssert.Equal(2, final.Length);
            TestAssert.True(final[0].Annotations.Single().Destination is { PageIndex: 1 },
                "Final resolves the bookmark on the visible inserted paragraph.");
            var original = Render(path, OoxPdfDocxMarkupMode.Original);
            TestAssert.Equal(2, original.Length);
            TestAssert.Contains("FOLLOWING PARAGRAPH", Text(original[1]));
            TestAssert.DoesNotContain("TARGET PARAGRAPH", Text(original[1]));
            TestAssert.Equal(0, original[0].Annotations.Count);
        });
    }

    public static void DocxTableRowRangeBookmarksKeepTheirPaintedDestination()
    {
        foreach (var mode in Modes)
        {
            PdfPage[] expected = RenderVariant("joined-tables", mode);
            TestAssert.Equal(2, expected.Length);
            TestAssert.Contains("FIRST ROW", Text(expected[0]));
            TestAssert.DoesNotContain("SECOND ROW", Text(expected[0]));
            TestAssert.Contains("SECOND ROW", Text(expected[1]));
            PdfLinkAnnotation link = expected[0].Annotations.Single();
            TestAssert.True(link.Destination is { PageIndex: 1, Left: > 0d, Top: > 0d } destination &&
                destination.Top <= expected[1].Height, "The target row starts on page two.");

            foreach (string variant in new[] { "row-range", "wrapped-row-range", "closed-range" })
            {
                PdfPage[] pages = RenderVariant(variant, mode);
                TestAssert.Equal(expected.Length, pages.Length);
                for (int pageIndex = 0; pageIndex < pages.Length; pageIndex++)
                    TestAssert.Equal(expected[pageIndex].Content, pages[pageIndex].Content);
                if (variant == "closed-range")
                    TestAssert.Equal(0, pages[0].Annotations.Count);
                else
                    TestAssert.Equal(link, pages[0].Annotations.Single());
            }
        }

        var final = RenderVariant("deleted-row", OoxPdfDocxMarkupMode.Final);
        TestAssert.Equal(0, final[0].Annotations.Count);
        TestAssert.DoesNotContain("SECOND ROW", string.Concat(final.Select(Text)));

        static PdfPage[] RenderVariant(string variant, OoxPdfDocxMarkupMode mode)
        {
            PdfPage[] pages = [];
            WithMutation("bookmark-before", (_, xml) => {
                (XElement start, XElement end, XElement target) = BookmarkSource(xml);
                target.ElementsBeforeSelf(W + "p").Last().Remove();
                start.Remove();
                end.Remove();
                XElement first = Row("FIRST ROW");
                XElement second = Row("SECOND ROW");
                if (variant == "joined-tables")
                    target.AddBeforeSelf(Table(first), start, Table(second), end);
                else if (variant == "wrapped-row-range")
                    target.AddBeforeSelf(Table(first, new XElement(W + "sdt",
                        new XElement(W + "sdtContent", start, second, end))));
                else if (variant == "closed-range")
                    target.AddBeforeSelf(Table(first, start, end, second));
                else
                {
                    if (variant == "deleted-row")
                        second.Element(W + "trPr")!.Add(new XElement(W + "del",
                            new XAttribute(W + "id", "99"), new XAttribute(W + "author", "Public")));
                    target.AddBeforeSelf(Table(first, start, second, end));
                }
                XElement section = xml.Descendants(W + "sectPr").Single();
                section.Element(W + "pgSz")!.SetAttributeValue(W + "w", "10000");
                section.Element(W + "pgSz")!.SetAttributeValue(W + "h", "8000");
                foreach (string side in new[] { "top", "bottom", "left", "right" })
                    section.Element(W + "pgMar")!.SetAttributeValue(W + side, "800");
            }, path => {
                var document = DocxTests.ReadDocx(path, mode);
                TestAssert.Equal(variant == "deleted-row" ? 1 : 2, document.Tables.Single().Rows.Count);
                pages = Renderer(mode).RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
            });
            return pages;
        }

        static XElement Row(string caption) => new(W + "tr",
            new XElement(W + "trPr", new XElement(W + "cantSplit"),
                new XElement(W + "trHeight", new XAttribute(W + "val", "4400"), new XAttribute(W + "hRule", "exact"))),
            new XElement(W + "tc", Paragraph(caption)));

        static XElement Table(params XElement[] children) => new(W + "tbl",
            new XElement(W + "tblPr", new XElement(W + "tblLayout", new XAttribute(W + "type", "fixed"))),
            new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", "3000"))), children);
    }

    public static void DocxNestedRowBookmarksFollowThePaintedMergeRestart()
    {
        foreach (var mode in Modes)
        {
            PdfPage plain = RenderTable(mode, merge: false).Single();
            PdfPage merged = RenderTable(mode, merge: true).Single();
            const string expectedText = "JUMP NESTED NEIGHBOR 1 NEIGHBOR 2 NEIGHBOR 3";
            TestAssert.Equal(expectedText, string.Join(' ', Text(plain).Split(' ', StringSplitOptions.RemoveEmptyEntries)));
            TestAssert.Equal(expectedText, string.Join(' ', Text(merged).Split(' ', StringSplitOptions.RemoveEmptyEntries)));
            PdfLinkAnnotation expected = plain.Annotations.Single();
            TestAssert.True(expected.Destination is { PageIndex: 0, Left: > 0d, Top: > 0d } target &&
                target.Top <= plain.Height, "The unmerged control targets the visible nested row on page one.");
            TestAssert.Equal(expected, merged.Annotations.Single());

            var split = RenderTable(mode, merge: true, pageHeight: 2300);
            TestAssert.Contains("JUMP", Text(split[0]));
            TestAssert.True(split.Skip(1).Any(page => Text(page).Contains("NEIGHBOR 3", StringComparison.Ordinal)),
                "The merge reaches a later physical page.");
            TestAssert.Equal(0, split.Sum(page => page.Annotations.Count));

            PdfPage clipped = RenderTable(mode, merge: true, clipNestedRow: true).Single();
            TestAssert.Contains("BEFORE TARGET", Text(clipped));
            TestAssert.DoesNotContain("NESTED", Text(clipped));
            TestAssert.Equal(0, clipped.Annotations.Count);
        }

        static PdfPage[] RenderTable(OoxPdfDocxMarkupMode mode, bool merge, int pageHeight = 6000, bool clipNestedRow = false)
        {
            var nested = Table(2000, 1,
                clipNestedRow ? Row(3600, new XElement(W + "tc", Paragraph("BEFORE TARGET"))) : null,
                new XElement(W + "bookmarkStart", new XAttribute(W + "id", 14), new XAttribute(W + "name", "NestedDestination")),
                new XElement(W + "tr", new XElement(W + "tc", Paragraph("NESTED"))),
                new XElement(W + "bookmarkEnd", new XAttribute(W + "id", 14)));
            var rows = Enumerable.Range(1, 3).Select(number => Row(960,
                new XElement(W + "tc",
                    merge ? new XElement(W + "tcPr", new XElement(W + "vMerge",
                        number == 1 ? new XAttribute(W + "val", "restart") : null)) : null,
                    number == 1 ? nested : null,
                    new XElement(W + "p")),
                new XElement(W + "tc", Paragraph($"NEIGHBOR {number}"))));
            var document = new XElement(W + "document", new XElement(W + "body",
                new XElement(W + "p", new XElement(W + "hyperlink", new XAttribute(W + "anchor", "NestedDestination"),
                    new XElement(W + "r", new XElement(W + "t", "JUMP")))),
                Table(3000, 2, rows),
                new XElement(W + "sectPr",
                    new XElement(W + "pgSz", new XAttribute(W + "w", 8640), new XAttribute(W + "h", pageHeight)),
                    new XElement(W + "pgMar", new XAttribute(W + "top", 480), new XAttribute(W + "bottom", 480),
                        new XAttribute(W + "left", 720), new XAttribute(W + "right", 720)))));
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/document.xml"] = document.ToString(SaveOptions.DisableFormatting)
            });
            using var package = OoxPackage.Open(input, default);
            var source = new DocxReader().Read(package, null, default, markupMode: mode);
            return Renderer(mode).RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
        }

        static XElement Row(int height, params XElement[] cells) => new(W + "tr",
            new XElement(W + "trPr", new XElement(W + "cantSplit"),
                new XElement(W + "trHeight", new XAttribute(W + "val", height), new XAttribute(W + "hRule", "exact"))),
            cells);

        static XElement Table(int width, int columns, params object?[] children) => new(W + "tbl",
            new XElement(W + "tblPr", new XElement(W + "tblLayout", new XAttribute(W + "type", "fixed"))),
            new XElement(W + "tblGrid", Enumerable.Range(0, columns)
                .Select(_ => new XElement(W + "gridCol", new XAttribute(W + "w", width)))), children);
    }

    public static void DocxCellBoundaryBookmarksKeepThePaintedCellDestination()
    {
        foreach (var mode in Modes)
        {
            foreach (bool nested in new[] { false, true })
            {
                PdfPage[] control = RenderCell("inside", nested, mode);
                TestAssert.Equal(2, control.Length);
                TestAssert.Contains("NEIGHBOR CELL", Text(control[1]));
                TestAssert.Contains("TARGET PARAGRAPH", Text(control[1]));
                var neighbor = DocxParagraphShadingTests.ReadRectangles(control[1].Content).Single(rect => rect.Color == "CC9944");
                PdfLinkAnnotation link = control[0].Annotations.Single();
                TestAssert.True(link.Destination is { PageIndex: 1, Left: { } x } && x > neighbor.X + neighbor.Width / 2d,
                    "The destination is in the second cell on page two.");

                foreach (string placement in new[] { "around-cell", "wrapped-cell" })
                {
                    PdfPage[] pages = RenderCell(placement, nested, mode);
                    TestAssert.True(control.Select(page => page.Content).SequenceEqual(pages.Select(page => page.Content)),
                        "The bookmark placement preserves the painted pages.");
                    TestAssert.Equal(link, pages[0].Annotations.Single());
                }
            }

            PdfPage[] closed = RenderCell("closed-range", nested: false, mode);
            TestAssert.Equal(2, closed.Length);
            TestAssert.Contains("TARGET PARAGRAPH", Text(closed[1]));
            TestAssert.Equal(0, closed[0].Annotations.Count);
        }

        static PdfPage[] RenderCell(string placement, bool nested, OoxPdfDocxMarkupMode mode)
        {
            PdfPage[] pages = [];
            WithMutation("bookmark-before", (_, xml) => {
                (XElement start, XElement end, XElement target) = BookmarkSource(xml);
                start.Remove();
                end.Remove();
                var block = new XElement(target);
                if (nested)
                    block = Table(new XElement(W + "tr", new XElement(W + "tc", block)), "1600");
                var cell = new XElement(W + "tc", block);
                if (nested) cell.Add(Paragraph(string.Empty));
                var row = new XElement(W + "tr", new XElement(W + "tc",
                    new XElement(W + "tcPr", new XElement(W + "shd", new XAttribute(W + "fill", "CC9944"))),
                    Paragraph("NEIGHBOR CELL")));
                switch (placement)
                {
                    case "inside":
                        block.AddBeforeSelf(start);
                        block.AddAfterSelf(end);
                        row.Add(cell);
                        break;
                    case "wrapped-cell":
                        row.Add(new XElement(W + "sdt", new XElement(W + "sdtContent", start, cell, end)));
                        break;
                    case "closed-range":
                        row.Add(start, end, cell);
                        break;
                    default:
                        row.Add(start, cell, end);
                        break;
                }
                target.ReplaceWith(Table(row, "2000", "4400"));
            }, path => pages = Render(path, mode));
            return pages;
        }

        static XElement Table(XElement row, params string[] widths) => new(W + "tbl",
            new XElement(W + "tblPr", new XElement(W + "tblLayout", new XAttribute(W + "type", "fixed"))),
            new XElement(W + "tblGrid", widths.Select(width => new XElement(W + "gridCol", new XAttribute(W + "w", width)))), row);
    }

    public static void DocxColumnBookmarksFollowTheAuthoredTableGrid()
    {
        foreach (var mode in Modes)
        foreach (bool spanned in new[] { false, true })
        {
            PdfPage[] control = RenderColumn("inside", spanned, mode);
            TestAssert.Equal(2, control.Length);
            TestAssert.Contains("FIRST CELL", Text(control[1]));
            TestAssert.Contains("TARGET PARAGRAPH", Text(control[1]));
            PdfLinkAnnotation expected = control[0].Annotations.Single();
            TestAssert.True(expected.Destination is { PageIndex: 1, Left: > 100d },
                "The control bookmark points to the second cell on page two.");
            foreach (string variant in new[] { "column", "wrapped", "closed", "unoccupied",
                         "row-boundary", "row-boundary-closed", "row-boundary-closed-in-cell",
                         "row-boundary-closed-before-cell", "inside-row", "inside-row-closed",
                         "between-cell-start", "between-cell-end", "end-after-paragraph", "end-in-paragraph",
                         "inline-start", "trailing-start", "inline-closed", "trailing-closed" })
            {
                PdfPage[] pages = RenderColumn(variant, spanned, mode);
                TestAssert.True(control.Select(page => page.Content).SequenceEqual(pages.Select(page => page.Content)),
                    "A column bookmark preserves the painted page content.");
                if (variant is "closed" or "unoccupied" or "row-boundary-closed" or "row-boundary-closed-in-cell"
                    or "row-boundary-closed-before-cell" or "inside-row-closed" or "between-cell-end"
                    or "end-after-paragraph" or "end-in-paragraph" or "inline-closed" or "trailing-closed")
                    TestAssert.Equal(0, pages[0].Annotations.Count);
                else
                    TestAssert.Equal(expected, pages[0].Annotations.Single());
            }

            var ordinary = RenderColumn("inside-first", spanned, mode)[0].Annotations.Single();
            TestAssert.True(ordinary.Destination?.Left < expected.Destination?.Left,
                "The ordinary inline target is inside the first cell.");
            TestAssert.Equal(ordinary, RenderColumn("inside-first-column", spanned, mode)[0].Annotations.Single());

            if (!spanned)
            {
                var pages = RenderColumn("between-cell-multiple", spanned, mode);
                var blockStarts = RenderColumn("cell-block-multiple", spanned, mode);
                TestAssert.Contains("THIRD CELL", Text(pages[1]));
                TestAssert.True(pages.Select(page => page.Content).SequenceEqual(blockStarts.Select(page => page.Content)),
                    "Moving the starts into their cells keeps the same painted content.");
                var links = pages[0].Annotations;
                TestAssert.Equal(3, links.Count);
                TestAssert.True(links[2].Destination is { PageIndex: 1, Left: > 200d },
                    "The ordinary bookmark points to the third cell.");
                TestAssert.Equal(links[2].Destination, links[0].Destination);
                TestAssert.Equal(links[2].Destination, links[1].Destination);
                TestAssert.True(links.SequenceEqual(blockStarts[0].Annotations),
                    "Both cell-block starts and the ordinary bookmark reach the same authored cell.");

                PdfPage[] open = RenderColumn("nested-after-target", spanned, mode);
                TestAssert.Contains("NESTED", Text(open[1]));
                TestAssert.Contains("TARGET PARAGRAPH", Text(open[1]));
                TestAssert.True(open[0].Annotations.Single().Destination is { PageIndex: 1, Left: > 100d },
                    "The open range reaches the selected column.");
                foreach (string variant in new[] { "nested-before", "nested-in-paragraph", "nested-in-row", "nested-in-table" })
                {
                    PdfPage[] closed = RenderColumn(variant, spanned, mode);
                    TestAssert.True(open.Select(page => page.Content).SequenceEqual(closed.Select(page => page.Content)),
                        "The nested bookmark boundary preserves all page paint.");
                    TestAssert.Equal(0, closed[0].Annotations.Count);
                }

                var mathRenderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
                    mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                        : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
                PdfPage[] mathOpen = RenderColumn("math-after-target", spanned, mode, mathRenderer);
                TestAssert.True(mathOpen[0].Annotations.Single().Destination is { PageIndex: 1, Left: > 100d },
                    "The open range still reaches the selected column beside the fraction.");
                TestAssert.Contains("TARGET PARAGRAPH", Text(mathOpen[1]));
                TestAssert.Contains("7", Text(mathOpen[1]));
                TestAssert.Contains("3", Text(mathOpen[1]));
                foreach (string variant in new[] { "math-after-equation", "math-at-root", "math-in-numerator" })
                {
                    PdfPage[] closed = RenderColumn(variant, spanned, mode, mathRenderer);
                    TestAssert.True(mathOpen.Select(page => page.Content).SequenceEqual(closed.Select(page => page.Content)),
                        "Moving an end marker into the equation preserves all page paint.");
                    TestAssert.Equal(0, closed[0].Annotations.Count);
                }
                foreach (string variant in new[] { "math-start-in-numerator", "math-start-at-root",
                             "math-start-before-numerator-end", "math-start-before-root-end" })
                {
                    PdfPage[] mathPages = RenderColumn(variant, spanned, mode, mathRenderer);
                    TestAssert.True(mathOpen.Select(page => page.Content).SequenceEqual(mathPages.Select(page => page.Content)),
                        "Moving a column bookmark start into a formula preserves both operands and the neighboring cells.");
                    if (variant is "math-start-before-numerator-end" or "math-start-before-root-end")
                        TestAssert.Equal(0, mathPages[0].Annotations.Count);
                    else
                        TestAssert.Equal(mathOpen[0].Annotations.Single(), mathPages[0].Annotations.Single());
                }

                PdfPage[] fieldOpen = RenderColumn("field-after-target", spanned, mode);
                TestAssert.True(fieldOpen[0].Annotations.Single().Destination is { PageIndex: 1, Left: > 100d },
                    "The open range reaches the target cell beside the computed field.");
                TestAssert.Contains("FIRST CELL2", Text(fieldOpen[1]));
                TestAssert.Contains("TARGET PARAGRAPH", Text(fieldOpen[1]));
                foreach (string variant in new[] { "field-after-result", "field-inside-result", "field-inside-control" })
                {
                    PdfPage[] closed = RenderColumn(variant, spanned, mode);
                    TestAssert.True(fieldOpen.Select(page => page.Content).SequenceEqual(closed.Select(page => page.Content)),
                        "Moving an end marker into the field preserves the computed page number and surrounding text.");
                    TestAssert.Equal(0, closed[0].Annotations.Count);
                }
                PdfPage[] locked = RenderColumn("field-locked", spanned, mode);
                TestAssert.Contains("FIRST CELL9999", Text(locked[1]));
                TestAssert.Equal(0, locked[0].Annotations.Count);

                PdfPage[] columnStart = RenderColumn("field-start-before", spanned, mode);
                var columnLink = columnStart[0].Annotations.Single();
                TestAssert.Equal(fieldOpen[0].Annotations.Single(), columnLink);
                foreach (string variant in new[] { "field-start-inside", "field-start-in-control", "field-start-closed" })
                {
                    PdfPage[] fieldPages = RenderColumn(variant, spanned, mode);
                    TestAssert.True(columnStart.Select(page => page.Content).SequenceEqual(fieldPages.Select(page => page.Content)),
                        "A column bookmark start in a cached result keeps the generated digit and both cells.");
                    if (variant == "field-start-closed") TestAssert.Equal(0, fieldPages[0].Annotations.Count);
                    else TestAssert.Equal(columnLink, fieldPages[0].Annotations.Single());
                }

                PdfPage[] ordinaryStart = RenderColumn("field-start-ordinary-before", spanned, mode);
                PdfPage[] ordinaryInside = RenderColumn("field-start-ordinary-inside", spanned, mode);
                var ordinaryLink = ordinaryStart[0].Annotations.Single();
                TestAssert.True(ordinaryLink.Destination?.Left < columnLink.Destination?.Left,
                    "An ordinary field bookmark targets the digit in the first cell.");
                TestAssert.Equal(ordinaryLink, ordinaryInside[0].Annotations.Single());
                TestAssert.True(ordinaryStart.Select(page => page.Content).SequenceEqual(ordinaryInside.Select(page => page.Content)),
                    "The ordinary result bookmark retains the same page paint as the field boundary.");
            }
        }

        static PdfPage[] RenderColumn(string variant, bool spanned, OoxPdfDocxMarkupMode mode, DocxRenderer? renderer = null)
        {
            PdfPage[] pages = [];
            WithMutation("bookmark-before", (_, xml) => {
                (XElement start, XElement end, XElement target) = BookmarkSource(xml);
                start.Remove();
                end.Remove();
                var first = new XElement(W + "tc", Paragraph("FIRST CELL"));
                var second = new XElement(W + "tc", new XElement(target));
                var row = new XElement(W + "tr");
                bool multipleStarts = variant is "between-cell-multiple" or "cell-block-multiple";
                int gridSize = multipleStarts ? 3 : spanned ? 5 : 2;
                if (spanned)
                {
                    row.Add(new XElement(W + "trPr", new XElement(W + "gridBefore", new XAttribute(W + "val", 1))));
                    foreach (var cell in new[] { first, second })
                        cell.AddFirst(new XElement(W + "tcPr", new XElement(W + "gridSpan", new XAttribute(W + "val", 2))));
                }
                row.Add(first, second);
                var table = new XElement(W + "tbl",
                    new XElement(W + "tblPr", new XElement(W + "tblLayout", new XAttribute(W + "type", "fixed"))),
                    new XElement(W + "tblGrid", Enumerable.Range(0, gridSize)
                        .Select(_ => new XElement(W + "gridCol", new XAttribute(W + "w", 1600)))), row);
                if (multipleStarts)
                {
                    var third = Paragraph("THIRD CELL");
                    third.AddFirst(new XElement(W + "bookmarkStart",
                        new XAttribute(W + "id", 12), new XAttribute(W + "name", "OrdinaryThird")));
                    third.Add(new XElement(W + "bookmarkEnd", new XAttribute(W + "id", 12)));
                    row.Add(new XElement(W + "tc", third));
                    start.SetAttributeValue(W + "colFirst", 2);
                    start.SetAttributeValue(W + "colLast", 2);
                    var nextParagraph = Paragraph("More context in the first cell");
                    first.Add(nextParagraph);
                    var another = new XElement(start);
                    another.SetAttributeValue(W + "id", 11);
                    another.SetAttributeValue(W + "name", "LaterThird");
                    if (variant == "cell-block-multiple")
                    {
                        nextParagraph.AddBeforeSelf(start);
                        second.Element(W + "p")!.AddBeforeSelf(another);
                    }
                    else
                    {
                        first.AddBeforeSelf(start);
                        second.AddBeforeSelf(another);
                    }
                    row.Add(end, new XElement(W + "bookmarkEnd", new XAttribute(W + "id", 11)));
                    var sourceLink = xml.Descendants(W + "hyperlink").Single();
                    var laterLink = new XElement(sourceLink);
                    var ordinaryLink = new XElement(sourceLink);
                    laterLink.SetAttributeValue(W + "anchor", "LaterThird");
                    ordinaryLink.SetAttributeValue(W + "anchor", "OrdinaryThird");
                    sourceLink.AddAfterSelf(laterLink, ordinaryLink);
                }
                else if (variant == "inside")
                {
                    XElement paragraph = second.Element(W + "p")!;
                    paragraph.Element(W + "r")!.AddBeforeSelf(start);
                    paragraph.Add(end);
                }
                else if (variant is "inside-first" or "inside-first-column")
                {
                    if (variant == "inside-first-column")
                    {
                        start.SetAttributeValue(W + "colFirst", spanned ? 2 : 0);
                        start.SetAttributeValue(W + "colLast", spanned ? 2 : 0);
                    }
                    first.Element(W + "p")!.Add(start, end);
                }
                else
                {
                    int column = variant == "unoccupied" ? gridSize : spanned ? 4 : 1;
                    start.SetAttributeValue(W + "colFirst", column);
                    start.SetAttributeValue(W + "colLast", column);
                    if (variant.StartsWith("nested-", StringComparison.Ordinal))
                    {
                        first.Element(W + "p")!.AddFirst(start);
                        var nestedParagraph = Paragraph("NESTED");
                        var nestedRow = new XElement(W + "tr", new XElement(W + "tc", nestedParagraph));
                        var nested = new XElement(W + "tbl",
                            new XElement(W + "tblPr", new XElement(W + "tblLayout", new XAttribute(W + "type", "fixed"))),
                            new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", 1100))), nestedRow);
                        first.Add(nested, Paragraph(string.Empty));
                        if (variant == "nested-before") nested.AddBeforeSelf(end);
                        else if (variant == "nested-in-paragraph") nestedParagraph.Add(end);
                        else if (variant == "nested-in-row") nestedRow.Add(end);
                        else if (variant == "nested-in-table") nested.Add(end);
                        else second.Element(W + "p")!.Add(end);
                    }
                    else if (variant.StartsWith("math-", StringComparison.Ordinal))
                    {
                        XNamespace math = OoxNamespaces.MathNamespace;
                        XElement paragraph = first.Element(W + "p")!;
                        var numerator = new XElement(math + "num", new XElement(math + "r", new XElement(math + "t", "7")));
                        var denominator = new XElement(math + "den", new XElement(math + "r", new XElement(math + "t", "3")));
                        var equation = new XElement(math + "oMath", new XElement(math + "f", numerator, denominator));
                        paragraph.Add(equation);
                        if (variant is "math-start-in-numerator" or "math-start-before-root-end")
                            numerator.AddFirst(start);
                        else if (variant is "math-start-at-root" or "math-start-before-numerator-end")
                            equation.AddFirst(start);
                        else
                            paragraph.AddFirst(start);
                        XElement endOwner = variant switch
                        {
                            "math-at-root" or "math-start-before-root-end" => equation,
                            "math-in-numerator" or "math-start-before-numerator-end" => numerator,
                            "math-after-target" or "math-start-in-numerator" or "math-start-at-root" => second.Element(W + "p")!,
                            _ => paragraph
                        };
                        endOwner.Add(end);
                    }
                    else if (variant.StartsWith("field-", StringComparison.Ordinal))
                    {
                        XElement paragraph = first.Element(W + "p")!;
                        var field = new XElement(W + "fldSimple", new XAttribute(W + "instr", " PAGE "),
                            new XElement(W + "r", new XElement(W + "t", "9999")));
                        var control = new XElement(W + "sdtContent");
                        if (variant is "field-inside-control" or "field-start-in-control")
                            field.Add(new XElement(W + "sdt", control));
                        if (variant == "field-locked")
                            field.SetAttributeValue(W + "fldLock", "1");
                        paragraph.Add(field);
                        switch (variant)
                        {
                            case "field-start-inside" or "field-start-closed" or "field-start-ordinary-inside":
                                field.AddFirst(start);
                                break;
                            case "field-start-in-control":
                                control.Add(start);
                                break;
                            case "field-start-before" or "field-start-ordinary-before":
                                field.AddBeforeSelf(start);
                                break;
                            default:
                                paragraph.AddFirst(start);
                                break;
                        }
                        if (variant is "field-start-ordinary-before" or "field-start-ordinary-inside")
                        {
                            start.SetAttributeValue(W + "colFirst", null);
                            start.SetAttributeValue(W + "colLast", null);
                        }
                        XElement endOwner = variant switch
                        {
                            "field-after-result" or "field-start-ordinary-before" or "field-start-ordinary-inside" => paragraph,
                            "field-after-target" or "field-start-before" or "field-start-inside" or "field-start-in-control" => second.Element(W + "p")!,
                            "field-inside-control" => control,
                            _ => field
                        };
                        endOwner.Add(end);
                    }
                    else if (variant is "inline-start" or "trailing-start" or "inline-closed" or "trailing-closed")
                    {
                        XElement owner = variant.StartsWith("inline", StringComparison.Ordinal)
                            ? first.Element(W + "p")! : first;
                        owner.Add(start);
                        if (variant.EndsWith("closed", StringComparison.Ordinal)) owner.Add(end);
                        else row.AddAfterSelf(end);
                    }
                    else if (variant == "between-cell-start")
                    {
                        second.AddBeforeSelf(start);
                        row.AddAfterSelf(end);
                    }
                    else if (variant is "between-cell-end" or "end-after-paragraph" or "end-in-paragraph")
                    {
                        row.AddBeforeSelf(start);
                        if (variant == "between-cell-end") second.AddBeforeSelf(end);
                        else if (variant == "end-after-paragraph") first.Add(end);
                        else first.Element(W + "p")!.Add(end);
                    }
                    else if (variant.StartsWith("row-boundary", StringComparison.Ordinal))
                    {
                        row.AddBeforeSelf(start);
                        if (variant == "row-boundary-closed") start.AddAfterSelf(end);
                        else if (variant == "row-boundary-closed-before-cell") first.AddBeforeSelf(end);
                        else if (variant == "row-boundary-closed-in-cell") first.Element(W + "p")!.AddBeforeSelf(end);
                        else row.AddAfterSelf(end);
                    }
                    else if (variant is "inside-row" or "inside-row-closed")
                    {
                        first.AddBeforeSelf(start);
                        if (variant == "inside-row-closed") start.AddAfterSelf(end);
                        else row.AddAfterSelf(end);
                    }
                    else
                    {
                        first.Element(W + "p")!.AddBeforeSelf(variant == "wrapped"
                            ? new XElement(W + "sdt", new XElement(W + "sdtContent", start)) : start);
                        if (variant == "closed") start.AddAfterSelf(end);
                        else row.Add(end);
                    }
                }
                target.ReplaceWith(table);
            }, path => pages = Render(path, mode, renderer));
            return pages;
        }
    }

    public static void DocxColumnBookmarksCrossRowsWithOmittedCells()
    {
        foreach (var mode in Modes)
        foreach (bool omitLeading in new[] { false, true })
        {
            var control = RenderRange("ordinary", omitLeading, mode);
            TestAssert.Equal(2, control.Length);
            var target = control[0].Annotations.Single();
            TestAssert.True(target.Destination is { PageIndex: 1 }, "The control points to the later row on page two.");
            TestAssert.Contains("LATER LEFT", Text(control[1]));
            TestAssert.Contains("LATER RIGHT", Text(control[1]));

            foreach (string variant in new[] { "open", "inline", "end-in-row", "end-between-rows", "end-before-cell", "end-outside-table" })
            {
                var pages = RenderRange(variant, omitLeading, mode);
                TestAssert.True(control.Select(page => page.Content).SequenceEqual(pages.Select(page => page.Content)), variant);
                if (variant is "open" or "inline")
                    TestAssert.Equal(target, pages[0].Annotations.Single());
                else
                    TestAssert.Equal(0, pages[0].Annotations.Count);
            }
        }

        static PdfPage[] RenderRange(string variant, bool omitLeading, OoxPdfDocxMarkupMode mode)
        {
            PdfPage[] pages = [];
            WithMutation("bookmark-before", (_, xml) =>
            {
                var (start, end, target) = BookmarkSource(xml);
                start.Remove();
                end.Remove();
                string grid = omitLeading ? "gridBefore" : "gridAfter";
                var firstText = Paragraph("STARTING ROW");
                var firstCell = new XElement(W + "tc", firstText);
                var firstRow = new XElement(W + "tr", OmittedGrid(), firstCell);
                var middle = new XElement(W + "tr", OmittedGrid(), new XElement(W + "tc", Paragraph("OMITTED AGAIN")));
                var left = new XElement(W + "tc", Paragraph("LATER LEFT"));
                var right = new XElement(W + "tc", Paragraph("LATER RIGHT"));
                var later = new XElement(W + "tr", left, right);
                var table = new XElement(W + "tbl",
                    new XElement(W + "tblPr", new XElement(W + "tblLayout", new XAttribute(W + "type", "fixed"))),
                    new XElement(W + "tblGrid", Enumerable.Range(0, 2).Select(_ => new XElement(W + "gridCol", new XAttribute(W + "w", 2400)))),
                    firstRow, middle, later);
                var selected = omitLeading ? left : right;
                target.ReplaceWith(table);
                if (variant == "ordinary")
                {
                    var paragraph = selected.Element(W + "p")!;
                    paragraph.AddFirst(start);
                    paragraph.Add(end);
                }
                else
                {
                    int column = omitLeading ? 0 : 1;
                    start.SetAttributeValue(W + "colFirst", column);
                    start.SetAttributeValue(W + "colLast", column);
                    if (variant == "inline") firstText.AddFirst(start);
                    else firstCell.AddFirst(start);
                    switch (variant)
                    {
                        case "end-in-row": firstRow.Add(end); break;
                        case "end-between-rows": firstRow.AddAfterSelf(end); break;
                        case "end-before-cell": selected.AddBeforeSelf(end); break;
                        case "end-outside-table": table.AddAfterSelf(end); break;
                        default: later.Add(end); break;
                    }
                }

                XElement OmittedGrid() => new(W + "trPr", new XElement(W + grid, new XAttribute(W + "val", 1)));
            }, path => pages = Render(path, mode));
            return pages;
        }
    }

    private static (XElement Start, XElement End, XElement Target) BookmarkSource(XDocument xml)
    {
        XElement start = xml.Descendants(W + "bookmarkStart").Single();
        return (start, xml.Descendants(W + "bookmarkEnd").Single(), start.Parent!);
    }

    private static void MoveBookmarkOutside(XElement start, XElement end, XElement target)
    {
        start.Remove();
        end.Remove();
        target.AddBeforeSelf(start);
        target.AddAfterSelf(end);
    }

    private static PdfPage[] Render(string path, OoxPdfDocxMarkupMode mode, DocxRenderer? renderer = null) =>
        (renderer ?? Renderer(mode)).RenderPagesAsync(DocxTests.ReadDocx(path, mode), null, default).ToBlockingEnumerable().ToArray();

    private static void CheckFinalTextDestination(string path, OoxPdfDocxMarkupMode mode, bool expectMultiplePages,
        bool exactEndpoint = true)
    {
        var document = DocxTests.ReadDocx(path, mode);
        var renderer = Renderer(mode);
        PdfPage[] pages = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
        if (expectMultiplePages) TestAssert.True(pages.Length > 2, "The target must wrap across pages.");
        PdfLinkDestination destination = pages[0].Annotations.Single().Destination!.Value;
        TestAssert.Equal(pages.Length-1, destination.PageIndex);
        var lastLine = renderer.InspectTextEmission(document).Lines.Last(line => line.ContainerStoryKind == "Body" &&
            line.Segments.Any(segment => !segment.IsTerminalLineSpace && segment.TextLength > 0));
        var lastSegment = lastLine.Segments.Last(segment => !segment.IsTerminalLineSpace && segment.TextLength > 0);
        if (exactEndpoint)
            TestAssert.True(Math.Abs(destination.Left!.Value - (lastSegment.X+lastSegment.Width-3d*lastSegment.FontSize/14d)) < .02d,
                "The end bookmark must use the final emitted endpoint and existing viewport context.");
        else
        {
            // Authored whitespace can end before layout-owned terminal spaces.
            // These transformed inputs qualify the final painted line; the
            // original controls above retain their exact endpoint assertions.
            double context = 3d*lastSegment.FontSize/14d;
            double left = lastLine.Segments.Where(segment => !segment.IsTerminalLineSpace && segment.TextLength > 0)
                .Min(segment => segment.X);
            TestAssert.True(destination.Left >= left-context && destination.Left <= lastSegment.X+lastSegment.Width-context,
                "The whitespace boundary must retain a destination within its final painted source line.");
        }
        TestAssert.True(destination.Top > lastSegment.BaselineY && destination.Top < lastSegment.BaselineY+lastSegment.PdfFontSize*2d,
            "The destination must belong to the final line, not an earlier wrapped fragment.");
    }

    private static readonly OoxPdfDocxMarkupMode[] Modes = [OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup];
    private static string Case(string id) => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
        "..", "..", "..", "Cases", "CompositionProbes", "section-nav-"+id+".docx"));
    private static string Text(PdfPage page) => DocxPageFootnoteNumberingTests.DecodeText(page);
    private static DocxRenderer Renderer(OoxPdfDocxMarkupMode mode) => new(new TestFaceFontResolver(), mode,
        mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
    private static XElement Paragraph(string text) => new(W+"p", new XElement(W+"r", new XElement(W+"t", text)));
    private static XElement Break() => new(W+"p", new XElement(W+"r", new XElement(W+"br", new XAttribute(W+"type", "page"))));

    private static void AddFooter(Dictionary<string,byte[]> parts, XElement section, string type, string text,
        bool appendPage = false, bool? lockSectionCount = null)
    {
        string name = "footer-"+type;
        section.AddFirst(new XElement(W+"footerReference", new XAttribute(W+"type", type), new XAttribute(R+"id", name)));
        XElement paragraph = Paragraph(text);
        if (appendPage)
        {
            paragraph.Descendants(W + "t").Single().SetAttributeValue(XNamespace.Xml + "space", "preserve");
            paragraph.Add(new XElement(W + "fldSimple", new XAttribute(W + "instr", "PAGE"),
                new XElement(W + "r", new XElement(W + "t", "99"))));
        }
        if (lockSectionCount is bool locked)
        {
            paragraph.Add(
                new XElement(W + "r", new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), " OF ")),
                FieldCharacter("begin", locked ? new XAttribute(W + "fldLock", "true") : null),
                new XElement(W + "r", new XElement(W + "instrText", new XAttribute(XNamespace.Xml + "space", "preserve"), " SECTIONPAGES ")),
                FieldCharacter("separate"),
                new XElement(W + "r", new XElement(W + "t", "7")),
                FieldCharacter("end"));
        }
        AddStoryPart(parts, name, "footer", new XElement(W+"ftr", paragraph));

        static XElement FieldCharacter(string type, XAttribute? locked = null) =>
            new(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", type), locked));
    }

    private static void AddStoryPart(Dictionary<string, byte[]> parts, string name, string kind, XElement story)
    {
        parts["word/"+name+".xml"] = Encoding.UTF8.GetBytes(story.ToString());
        var rels = XDocument.Parse(Encoding.UTF8.GetString(parts["word/_rels/document.xml.rels"]));
        rels.Root!.Add(new XElement(rels.Root.Name.Namespace+"Relationship", new XAttribute("Id", name), new XAttribute("Target", name+".xml"), new XAttribute("Type", R.NamespaceName+"/"+kind)));
        parts["word/_rels/document.xml.rels"] = Encoding.UTF8.GetBytes(rels.ToString());
        var types = XDocument.Parse(Encoding.UTF8.GetString(parts["[Content_Types].xml"]));
        types.Root!.Add(new XElement(types.Root.Name.Namespace+"Override", new XAttribute("PartName", "/word/"+name+".xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml."+kind+"+xml")));
        parts["[Content_Types].xml"] = Encoding.UTF8.GetBytes(types.ToString());
    }

    private static void WithMutation(string id, Action<Dictionary<string,byte[]>,XDocument> mutate, Action<string> check) =>
        WithDocumentMutation(Case(id), mutate, check);

    private static void WithDocumentMutation(string path, Action<Dictionary<string,byte[]>,XDocument> mutate, Action<string> check)
    {
        using var archive = ZipFile.OpenRead(path);
        var parts = archive.Entries.ToDictionary(entry => entry.FullName, entry => {
            using var source = entry.Open(); using var bytes = new MemoryStream(); source.CopyTo(bytes); return bytes.ToArray();
        });
        var xml = XDocument.Parse(Encoding.UTF8.GetString(parts["word/document.xml"]));
        mutate(parts, xml);
        parts["word/document.xml"] = Encoding.UTF8.GetBytes(xml.ToString());
        string mutated = TestFixtures.WriteTempPackage(".docx", parts);
        try { check(mutated); } finally { File.Delete(mutated); }
    }
}
