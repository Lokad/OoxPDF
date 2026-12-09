using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxAuthoredZeroTableIndentsKeepIndependentWordAnchors()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent authored-zero origins use installed Windows fonts.");
        CheckTableGridOrigins(null, "table-zero-indents-office.json");
    }

    public static void DocxAuthoredTableMarginsKeepIndependentBorderedWordOrigins()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent bordered-margin origins use installed Windows fonts.");
        CheckTableGridOrigins(null, "table-implicit-border-origins-office.json");
    }

    public static void DocxAuthoredTableMarginPresenceKeepsUnsetAndStaticGridFallbacks()
    {
        foreach (double? margin in new double?[] { null, 0d, 10d })
        foreach (string width in new[] { "4", "16" })
        {
            var paragraph = DocxTests.CreateDocxLayoutParagraph("Public cell", 11d, 16d);
            var borders = new[] { new DocxTableCellBorder("left", "single", "000000", width) };
            var cell = new DocxTableCell([paragraph], null, null, null, null, borders,
                DocxTableCellMargins.Empty with { LeftPoints = margin, RightPoints = margin });
            var basis = new DocxTable("fixed", [200d], [new DocxTableRow([cell], null)]);
            foreach (bool authored in new[] { false, true })
            {
                var page = LayoutSharedTable(authored ? basis with { IndentPoints = 0d } : basis);
                var flowing = page.Items.OfType<DocxTableRowLayout>().Single().Cells.Single();
                var stationary = page.StaticTableRows.Single().Cells.Single();
                TestAssert.True(Math.Abs(stationary.X - (authored ? flowing.X : page.MarginLeft)) < .001d,
                    "Static containers keep an implicit grid origin; explicit zero indentation owns the same text anchor as body flow.");
                TestAssert.Equal(flowing.Width, stationary.Width);
                if (authored || margin is not null)
                    TestAssert.True(Math.Abs(flowing.TextLines.Single().X - page.MarginLeft) < .001d,
                        "Authored indentation or margins own flowing first text, including a visible starting border.");
                else
                    TestAssert.Equal(stationary.X, flowing.X);
            }
        }
    }

    public static void DocxInlineCompositionTableGridOriginsMatchIndependentWord()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent table-grid typography requires installed Windows fonts.");
        CheckTableGridOrigins(null);
    }

    public static void DocxInlineCompositionSignedTableIndentsMatchIndependentWord()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent signed-table typography requires installed Windows fonts.");
        CheckTableGridOrigins(null, "table-signed-indents-office.json");
    }

    public static void DocxInlineCompositionSignedTableIndentsKeepContainerWidthAndOneGrid()
    {
        string directory = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "TableGridOrigins"));
        using var gold = JsonDocument.Parse(File.ReadAllText(Path.Combine(directory, "table-signed-indents-office.json")));
        foreach (var row in gold.RootElement.GetProperty("Rows").EnumerateArray()
            .Where(row => row.GetProperty("Mode").GetString() == "final-preserve"))
        {
            string id = row.GetProperty("Id").GetString()!;
            var source = ReadMutation("TableGridOrigins/" + id, OoxPdfDocxMarkupMode.Final, false, false);
            TestAssert.True(source.BodyElements.OfType<DocxTableElement>().Single().Table.IndentPoints < 0d,
                "The reader preserves the authored signed indentation.");
            var layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(source, new DocxTests.FamilyWidthTextMeasurer(), default);
            var body = layout.Pages[0].Items.OfType<DocxTextLineLayout>().First();
            var rows = layout.Pages.SelectMany(page => page.Items.OfType<DocxTableRowLayout>()).ToArray();
            var first = rows[0].Cells[0];
            var text = first.TextLines.First(line => line.Text.StartsWith("Before inline", StringComparison.Ordinal));
            TestAssert.True(Math.Abs(text.X - body.X - row.GetProperty("LogicalFirstCellOffsetPoints").GetDouble()) < .002d,
                id + ": the signed first-text offset belongs to the shared grid.");
            TestAssert.True(rows.All(item => Math.Abs(item.Cells[0].X - first.X) < .002d),
                "Rows keep one grid when the table hangs into the margin.");
            TestAssert.True(Math.Abs(first.Width - row.GetProperty("WordCellWidthPoints").GetDouble()) < .1d,
                id + ": hanging placement preserves the independent Word fixed/auto/percentage width.");
        }
    }

    public static void DocxUnsizedGridUsesAgreeingCellWidths()
    {
        const string fixture = "TableGridOrigins/table-signed-indent-auto";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var control = ReadMutation(fixture, mode, false, false);
            var expected = renderer.RenderPagesAsync(control, null, default).ToBlockingEnumerable().ToArray();
            foreach (string? width in new[] { null, "0" })
            {
                var source = ReadMutation(fixture, mode, false, false, (xml, w, _) =>
                    xml.Descendants(w + "gridCol").Single().SetAttributeValue(w + "w", width));

                TestAssert.Equal(300d, source.Tables.Single().ColumnWidthsPoints.Single());
                var rendered = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
                AssertMathContentControlPages(expected, rendered);
            }
        }
    }

    public static void DocxCoarseSavedTableGridRecoversAgreeingTracks()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var refined = Read(mode, [2000, 2400]);
            var explicitGrid = Read(mode, [2000, 1100, 1300]);
            TestAssert.True(refined.Tables.Single().ColumnWidthsPoints.SequenceEqual(new[] { 100d, 55d, 65d }),
                "Agreeing cell partitions split the coarse track without moving the saved seam.");
            var renderer = MathContentControlRenderer(mode);
            AssertMathContentControlPages(renderer.RenderPagesAsync(explicitGrid, null, default).ToBlockingEnumerable().ToArray(),
                renderer.RenderPagesAsync(refined, null, default).ToBlockingEnumerable().ToArray());

            var conflictingSpan = Read(mode, [2000, 2400], spanWidth: 2500);
            TestAssert.True(conflictingSpan.Tables.Single().ColumnWidthsPoints.SequenceEqual(new[] { 100d, 120d }),
                "A row requesting more width retains the existing grid.");
            var conflictingSeam = Read(mode, [1800, 2600]);
            TestAssert.True(conflictingSeam.Tables.Single().ColumnWidthsPoints.SequenceEqual(new[] { 90d, 130d }),
                "A cell partition must preserve every saved seam, even when totals agree.");
        }

        static DocxDocument Read(OoxPdfDocxMarkupMode mode, int[] saved, int spanWidth = 2400) =>
            ReadMutation("TableGridOrigins/table-signed-indent-auto", mode, false, false, (xml, w, _) =>
            {
                XElement table = xml.Descendants(w + "tbl").Single();
                table.Element(w + "tblGrid")!.ReplaceNodes(saved.Select(width => new XElement(w + "gridCol",
                    new XAttribute(w + "w", width))));
                table.Elements(w + "tr").Remove();
                table.Add(
                    new XElement(w + "tr", Cell(2000, "Opening"), Cell(spanWidth, "Shared span", 2)),
                    new XElement(w + "tr", Cell(2000, "Left"), Cell(1100, "Middle"), Cell(1300, "Right")));

                XElement Cell(int width, string text, int span = 1) => new(w + "tc",
                    new XElement(w + "tcPr",
                        new XElement(w + "tcW", new XAttribute(w + "type", "dxa"), new XAttribute(w + "w", width)),
                        span == 1 ? null : new XElement(w + "gridSpan", new XAttribute(w + "val", span))),
                    new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", text))));
            });
    }

    public static void DocxNestedAutomaticTableNegativeIndentUsesContainingCellOrigin()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var unindented = Render(null);
            var hanging = Render(-216);
            AssertMathContentControlPages(unindented, hanging);
            TestAssert.True(Render(0)[0].Content != unindented[0].Content,
                "An authored zero retains its existing first-text origin.");
            TestAssert.True(Render(-216, fixedLayout: true)[0].Content != Render(null, fixedLayout: true)[0].Content,
                "Fixed nested layout retains its authored indentation.");

            var source = Read(mode, -216, fixedLayout: false);
            var page = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(source, new DocxTests.FamilyWidthTextMeasurer(), default).Pages.Single();
            var parent = page.Items.OfType<DocxTableRowLayout>().First().Cells.Single();
            var firstChildLine = parent.NestedRows.Single().Cells.Single().TextLines.Single();
            TestAssert.True(firstChildLine.X > parent.X && firstChildLine.X < parent.X + parent.Width,
                "The first nested label remains inside its parent's visible cell bounds.");

            Lokad.OoxPdf.Pdf.PdfPage[] Render(int? indent, bool fixedLayout = false) =>
                renderer.RenderPagesAsync(Read(mode, indent, fixedLayout), null, default).ToBlockingEnumerable().ToArray();
        }

        static DocxDocument Read(OoxPdfDocxMarkupMode mode, int? indent, bool fixedLayout) =>
            ReadMutation("TableGridOrigins/table-signed-indent-auto", mode, false, false, (xml, w, _) =>
            {
                XElement outer = xml.Descendants(w + "tbl").Single();
                var nested = new XElement(outer);
                var properties = nested.Element(w + "tblPr")!;
                properties.Element(w + "tblInd")!.Remove();
                if (indent is { } value)
                    properties.Add(new XElement(w + "tblInd", new XAttribute(w + "type", "dxa"), new XAttribute(w + "w", value)));
                if (fixedLayout)
                    properties.Add(new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed")));
                nested.Descendants(w + "gridCol").Single().SetAttributeValue(w + "w", 1700);
                nested.Elements(w + "tr").Last().Remove();
                var nestedCell = nested.Element(w + "tr")!.Element(w + "tc")!;
                nestedCell.Descendants(w + "tcW").Single().SetAttributeValue(w + "w", 1700);
                nestedCell.Element(w + "p")!.ReplaceWith(new XElement(w + "p",
                    new XElement(w + "r", new XElement(w + "t", "Nested label"))));
                outer.Element(w + "tr")!.Element(w + "tc")!.Add(nested, new XElement(w + "p"));
            });
    }

    public static void DocxAbsentPreferredWidthUnitsUseTwips()
    {
        const string fixture = "TableGridOrigins/table-signed-indent-auto";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = MathContentControlRenderer(mode);
        var typed = Read("dxa");
        var omitted = Read(null);
        var table = omitted.Tables.Single();
        TestAssert.Equal((DocxTableWidthKind.Dxa, (double?)300d), table.EffectivePreferredWidth);
        TestAssert.Equal((string?)null, table.PreferredWidthType);
        TestAssert.Equal((double?)300d, table.Rows[0].Cells[0].NoWrapWidthFloorPoints);
        TestAssert.Equal((string?)null, table.Rows[0].Cells[0].PreferredWidthType);
        AssertMathContentControlPages(renderer.RenderPagesAsync(typed, null, default).ToBlockingEnumerable().ToArray(),
            renderer.RenderPagesAsync(omitted, null, default).ToBlockingEnumerable().ToArray());

        static DocxDocument Read(string? type) =>
            ReadMutation(fixture, mode, false, false, (xml, w, _) =>
            {
                var table = xml.Descendants(w + "tbl").Single();
                var width = table.Element(w + "tblPr")!.Element(w + "tblW")!;
                width.SetAttributeValue(w + "w", "6000");
                width.SetAttributeValue(w + "type", type);
                var cell = table.Element(w + "tr")!.Element(w + "tc")!.Element(w + "tcPr")!;
                cell.Element(w + "tcW")!.SetAttributeValue(w + "type", type);
                cell.Add(new XElement(w + "noWrap"));
            });
    }

    public static void DocxAbsentPreferredWidthValuesUseZero()
    {
        const string fixture = "TableGridOrigins/table-signed-indent-auto";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = MathContentControlRenderer(mode);
        foreach (string type in new[] { "dxa", "pct" })
        {
            var zero = Read(type, "0");
            var omitted = Read(type, null);
            TestAssert.Equal((DocxTableWidthKind.Auto, (double?)null), omitted.Tables.Single().EffectivePreferredWidth);
            TestAssert.Equal((string?)null, omitted.Tables.Single().PreferredWidthValue);
            AssertMathContentControlPages(renderer.RenderPagesAsync(zero, null, default).ToBlockingEnumerable().ToArray(),
                renderer.RenderPagesAsync(omitted, null, default).ToBlockingEnumerable().ToArray());
        }

        static DocxDocument Read(string type, string? value) =>
            ReadMutation(fixture, mode, false, false, (xml, w, _) =>
            {
                var width = xml.Descendants(w + "tblW").Single();
                width.SetAttributeValue(w + "type", type);
                width.SetAttributeValue(w + "w", value);
            });
    }

    public static void DocxUnsizedGridCompletesDistinctColumnsOnlyWhenWidthsAgree()
    {
        const string fixture = "TableGridOrigins/table-signed-indent-auto";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = MathContentControlRenderer(mode);
        var savedWidths = ReadTwoColumns("2400", "3600");
        var cellWidths = ReadTwoColumns(null, "0");

        TestAssert.True(cellWidths.Tables.Single().ColumnWidthsPoints.SequenceEqual(new[] { 120d, 180d }),
            "Both rows supply the same two distinct widths.");
        var expected = renderer.RenderPagesAsync(savedWidths, null, default).ToBlockingEnumerable().ToArray();
        var rendered = renderer.RenderPagesAsync(cellWidths, null, default).ToBlockingEnumerable().ToArray();
        AssertMathContentControlPages(expected, rendered);

        var mixedGrid = ReadTwoColumns(null, "3600");
        var conflicting = ReadTwoColumns(null, "0", lastCellWidth: "3400");
        var fixedWidth = ReadTwoColumns(null, "0", preferredWidth: "5000");
        var tinySavedWidth = ReadTwoColumns("0.001pt", "0");
        TestAssert.True(mixedGrid.Tables.Single().ColumnWidthsPoints.SequenceEqual(new[] { 72d, 180d }),
            "A partially saved grid keeps its existing track widths.");
        TestAssert.True(conflicting.Tables.Single().ColumnWidthsPoints.SequenceEqual(new[] { 72d, 0d }),
            "Disagreeing rows keep the existing fallback.");
        TestAssert.True(fixedWidth.Tables.Single().ColumnWidthsPoints.SequenceEqual(new[] { 72d, 0d }),
            "An explicit total width keeps the existing track widths.");
        TestAssert.True(tinySavedWidth.Tables.Single().ColumnWidthsPoints.SequenceEqual(new[] { 0d, 0d }),
            "A saved nonzero physical width can round to zero twips.");

        static DocxDocument ReadTwoColumns(string? firstSavedWidth, string secondSavedWidth,
            string lastCellWidth = "3600", string? preferredWidth = null) =>
            ReadMutation(fixture, mode, false, false, (xml, w, _) =>
            {
                var table = xml.Descendants(w + "tbl").Single();
                var grid = table.Element(w + "tblGrid")!;
                grid.Element(w + "gridCol")!.SetAttributeValue(w + "w", firstSavedWidth);
                grid.Add(new XElement(w + "gridCol", new XAttribute(w + "w", secondSavedWidth)));
                if (preferredWidth is not null)
                {
                    var width = table.Element(w + "tblPr")!.Element(w + "tblW")!;
                    width.SetAttributeValue(w + "type", "dxa");
                    width.SetAttributeValue(w + "w", preferredWidth);
                }

                var rows = table.Elements(w + "tr").ToArray();
                foreach (var row in rows)
                {
                    row.Element(w + "tc")!.Element(w + "tcPr")!.Element(w + "tcW")!.SetAttributeValue(w + "w", "2400");
                    row.Add(new XElement(w + "tc",
                        new XElement(w + "tcPr", new XElement(w + "tcW", new XAttribute(w + "type", "dxa"),
                            new XAttribute(w + "w", row == rows[^1] ? lastCellWidth : "3600"))),
                        new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", "Second column")))));
                }
            });
    }

    public static void DocxInlineCompositionAuthoredCellMarginsKeepOneGridAcrossRows()
    {
        foreach (string id in new[] { "table-origin-direct-wide", "table-origin-cell-wide", "table-origin-style-zero" })
        {
            var source = ReadMutation("TableGridOrigins/" + id, OoxPdfDocxMarkupMode.Final, false, false);
            var layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(source, new DocxTests.FamilyWidthTextMeasurer(), default);
            var body = layout.Pages[0].Items.OfType<DocxTextLineLayout>().First();
            var rows = layout.Pages.SelectMany(page => page.Items.OfType<DocxTableRowLayout>()).ToArray();
            var cellText = rows[0].Cells[0].TextLines.First(line => line.Text.StartsWith("Before inline", StringComparison.Ordinal));
            TestAssert.True(Math.Abs(body.X - cellText.X) < 1e-9d,
                "An authored starting margin belongs to the shared grid, so first text stays at the container origin.");
            TestAssert.True(rows.All(row => Math.Abs(row.Cells[0].X - rows[0].Cells[0].X) < 1e-9d),
                "All rows keep the same first grid edge even when cell margins differ.");
        }
    }

    internal static void CheckTableGridOrigins(IFontResolver? resolver, string goldenFile = "table-grid-origins-office.json")
    {
        string directory = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "TableGridOrigins"));
        using var gold = JsonDocument.Parse(File.ReadAllText(Path.Combine(directory, goldenFile)));
        foreach (var row in gold.RootElement.GetProperty("Rows").EnumerateArray())
        {
            string id = row.GetProperty("Id").GetString()!;
            TestAssert.Equal(row.GetProperty("InputSha256").GetString(), Convert.ToHexString(
                SHA256.HashData(File.ReadAllBytes(Path.Combine(directory, id + ".docx")))));
            bool final = row.GetProperty("Mode").GetString() == "final-preserve";
            var mode = final ? OoxPdfDocxMarkupMode.Final : OoxPdfDocxMarkupMode.AllMarkup;
            List<(string Text, double X, double Y)>? original = null;
            foreach (bool transformed in new[] { false, true })
            {
                var source = ReadMutation("TableGridOrigins/" + id, mode, transformed, transformed);
                var pages = new DocxRenderer(resolver, mode, final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup).RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
                var shows = pages.SelectMany((page, index) => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
                    usePageCoordinates: true).Select(show => (Page: index + 1, Height: page.Height, Show: show))).ToArray();
                var lines = shows.GroupBy(item => (item.Page, item.Show.Y)).Select(group => {
                    var ordered = group.OrderBy(item => item.Show.X).ToArray();
                    return (group.Key.Page, Text: string.Concat(ordered.Select(item => item.Show.Text)), First: ordered[0]);
                }).ToArray();
                foreach (string prefix in new[] { "Before public math table.", "Before inline", "after equation.", "After public math table." })
                    TestAssert.Equal(1, lines.Count(line => line.Text.Contains(prefix, StringComparison.Ordinal)));
                TestAssert.Equal(4, pages.Sum(page => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page).Count(show =>
                    page.Fonts.Any(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal) && ReferenceEquals(font.Font, show.Font)))));
                var anchors = new List<(string Text, double X, double Y)>();
                foreach (var anchor in row.GetProperty("Anchors").EnumerateArray())
                {
                    string text = anchor.GetProperty("Text").GetString()!.TrimEnd();
                    var actual = lines.Single(line => line.Text.StartsWith(text, StringComparison.Ordinal));
                    var first = actual.First;
                    anchors.Add((text, first.Show.X, first.Show.Y));
                    TestAssert.Equal(anchor.GetProperty("Page").GetInt32(), actual.Page);
                    if (resolver is not null) continue;
                    TestAssert.True(Math.Abs(first.Show.X - anchor.GetProperty("X").GetDouble()) < 1d,
                        id + ": first text and surrounding flow retain independent one-point Word X geometry.");
                    TestAssert.True(Math.Abs(first.Height - first.Show.Y - anchor.GetProperty("Y").GetDouble()) < 1d &&
                        Math.Abs(first.Show.Size - anchor.GetProperty("Size").GetDouble()) < .1d,
                        id + ": the grid-origin change preserves independent Word baseline/size geometry.");
                }
                if (resolver is not null)
                {
                    double expectedDelta = row.TryGetProperty("LogicalFirstCellOffsetPoints", out var logicalOffset)
                        ? logicalOffset.GetDouble() : row.GetProperty("Anchors")[1].GetProperty("X").GetDouble() -
                        row.GetProperty("Anchors")[0].GetProperty("X").GetDouble();
                    TestAssert.True(Math.Abs(anchors[1].X - anchors[0].X - expectedDelta) < .002d,
                        "Starting-margin ownership is independent of the selected portable font.");
                }
                if (original is not null)
                    foreach (var pair in original.Zip(anchors))
                        TestAssert.True(pair.First.Text == pair.Second.Text && Math.Abs(pair.First.X - pair.Second.X) < .002d &&
                            Math.Abs(pair.First.Y - pair.Second.Y) < .002d, "Bookmarks and run splitting preserve the shared table grid and source content.");
                original = anchors;
            }
        }
    }
}
