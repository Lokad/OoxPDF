using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxSingleSkippedGridColumnUsesUncontestedAbsoluteWidth()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (bool leading in new[] { true, false })
        {
            var renderer = MathContentControlRenderer(mode);
            var expectedDiagnostics = new List<OoxPdfDiagnostic>();
            var saved = ReadSkippedMathGrid(mode, leading, "3000");
            var expected = renderer.RenderPagesAsync(saved, expectedDiagnostics.Add, default).ToBlockingEnumerable().ToArray();
            var page = expected.Single();

            TestAssert.Equal("x+2y", ZeroAreaMathText(expected).Normalize(NormalizationForm.FormKC));
            string prose = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
                usePageCoordinates: true, honorActualText: false).Select(show => show.Text));
            TestAssert.Contains("Before public math table.", prose);
            TestAssert.Contains("After public math table.", prose);
            TestAssert.True(expectedDiagnostics.Any(item => item.Id == "DOCX_APPROXIMATED_EQUATION"),
                "The saved-grid control renders its display fraction.");

            var rule = DocxNoteClippingTests.ReadPhysicalPaintFrames(page, includeVisibleFills: true)
                .Single(frame => frame.Block.EndsWith(" re f", StringComparison.Ordinal));
            string[] fields = rule.Block.Split(' ');
            double left = rule.Transform.M31 + double.Parse(fields[0], CultureInfo.InvariantCulture) * rule.Transform.M11;
            double width = double.Parse(fields[2], CultureInfo.InvariantCulture) * rule.Transform.M11;
            TestAssert.True(Math.Abs(rule.Clip.Width - 150d) < .01d &&
                width > 0d && left >= rule.Clip.X && left + width <= rule.Clip.X + rule.Clip.Width,
                "The saved-grid fraction rule paints within the 150pt content cell.");

            foreach (string? savedWidth in new[] { null, "0" })
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var source = ReadSkippedMathGrid(mode, leading, savedWidth, "dxa", "3000");
                var actual = renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
                AssertMathContentControlPages(expected, actual);
                TestAssert.True(expectedDiagnostics.SequenceEqual(diagnostics),
                    "Completing an unsized gap retains the saved-grid diagnostic disposition.");
            }
        }
    }

    public static void DocxSkippedGridColumnKeepsUnqualifiedWidthFallbacks()
    {
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = MathContentControlRenderer(mode);
        var cases = new (string? SavedWidth, string GapType, string GapWidth, int SkippedTracks)[]
        {
            ("2400", "dxa", "3000", 1),
            (null, "dxa", "invalid", 1),
            (null, "pct", "2500", 1),
            (null, "dxa", "3000", 2)
        };
        foreach (var (saved, gapType, gapWidth, skippedTracks) in cases)
        {
            var control = ReadSkippedMathGrid(mode, leading: true, saved, skippedTracks: skippedTracks);
            var source = ReadSkippedMathGrid(mode, leading: true, saved, gapType, gapWidth, skippedTracks);
            var expected = renderer.RenderPagesAsync(control, null, default).ToBlockingEnumerable().ToArray();
            var actual = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            AssertMathContentControlPages(expected, actual);
        }

        var agreeingRows = ReadSkippedMathGrid(mode, true, null, "dxa", "3000", followingGapWidth: "3000");
        var conflictingRows = ReadSkippedMathGrid(mode, true, null, "dxa", "3000", followingGapWidth: "2800");
        TestAssert.Equal(150d, agreeingRows.Tables.Single().ColumnWidthsPoints[0]);
        TestAssert.Equal(72d, conflictingRows.Tables.Single().ColumnWidthsPoints[0]);
    }

    private static DocxDocument ReadSkippedMathGrid(OoxPdfDocxMarkupMode mode, bool leading, string? savedWidth,
        string? gapType = null, string? gapWidth = null, int skippedTracks = 1, string? followingGapWidth = null) =>
        ReadMutation("docx-omml-table-display-two-columns", mode, false, false, (xml, w, _) =>
        {
            var table = xml.Descendants(w + "tbl").Single();
            var row = table.Element(w + "tr")!;
            row.Elements(w + "tc").First().Remove();

            var rowProperties = new XElement(w + "trPr",
                new XElement(w + (leading ? "gridBefore" : "gridAfter"), new XAttribute(w + "val", skippedTracks)));
            if (gapType is not null)
                rowProperties.Add(new XElement(w + (leading ? "wBefore" : "wAfter"),
                    new XAttribute(w + "type", gapType), new XAttribute(w + "w", gapWidth!)));
            row.AddFirst(rowProperties);

            var grid = table.Element(w + "tblGrid")!;
            var skipped = grid.Elements(w + "gridCol").ElementAt(leading ? 0 : 1);
            skipped.SetAttributeValue(w + "w", savedWidth);
            if (skippedTracks == 2) skipped.AddAfterSelf(new XElement(w + "gridCol"));
            if (followingGapWidth is not null)
            {
                var followingRow = new XElement(row);
                followingRow.Element(w + "trPr")!.Element(w + (leading ? "wBefore" : "wAfter"))!
                    .SetAttributeValue(w + "w", followingGapWidth);
                row.AddAfterSelf(followingRow);
            }
        });
}
