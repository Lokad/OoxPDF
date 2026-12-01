using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxInlineCompositionCellConnectorsKeepMathAndFirstSourceAttachment()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Native connector content uses installed Windows fonts.");
        CheckCellConnectorContent(null, compareOfficeAnchors: true);
    }

    internal static void CheckCellConnectorContent(IFontResolver? resolver, bool compareOfficeAnchors = false)
    {
        string folder = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "CompositionProbes"));
        using var golden = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "cell-connectors-office.json")));
        using var anchors = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "cell-connectors-first-office.json")));
        var rows = golden.RootElement.GetProperty("Rows").EnumerateArray().ToArray();
        var anchorRows = anchors.RootElement.GetProperty("Rows").EnumerateArray()
            .ToDictionary(row => row.GetProperty("Id").GetString()!, StringComparer.Ordinal);
        TestAssert.Equal(rows.Length, anchorRows.Count);
        foreach (var row in rows)
        {
            string id = row.GetProperty("Id").GetString()!;
            var anchorRow = anchorRows[id];
            TestAssert.Equal(row.GetProperty("InputSha256").GetString(), anchorRow.GetProperty("InputSha256").GetString());
            TestAssert.Equal(row.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(Path.Combine(folder, id + ".docx")))));
            var document = ReadMutation("CompositionProbes/" + id, OoxPdfDocxMarkupMode.AllMarkup, false, false);
            var renderer = new DocxRenderer(resolver, OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var page = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true).ToArray();
            var fonts = page.Fonts.Where(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal)).Select(font => font.Font).ToHashSet();
            var math = shows.Where(show => fonts.Contains(show.Font)).ToArray();
            TestAssert.Equal(row.GetProperty("MathGlyphCount").GetInt32(), math.Length);
            TestAssert.Equal(row.GetProperty("MathText").GetString(), string.Concat(math.Select(show => show.Text)).Normalize(NormalizationForm.FormKC));
            TestAssert.Equal(row.GetProperty("ImageCount").GetInt32(), page.Images.Count);
            // A line paints its prose before its math, so math operations can
            // sit between two wrapped prose words in paint order. Screen prose
            // separately; the independent math text/count checks above remain.
            string prose = Regex.Replace(
                string.Join(" ", shows.Where(show => !fonts.Contains(show.Font)).Select(show => show.Text)), @"\s+", " ").Trim();
            foreach (var text in row.GetProperty("ExpectedText").EnumerateArray())
                TestAssert.Contains(text.GetString()!, prose);
            var summary = shows.First(show => show.Text.Contains("Summary:", StringComparison.Ordinal));
            var anchor = renderer.InspectMarkupBalloons(document).MaxBy(balloon => balloon.Y)!;
            TestAssert.True(Math.Abs(anchor.AnchorConnectorX - summary.X) < .01d,
                "The first connector starts at its printed source paragraph on both font platforms.");
            if (compareOfficeAnchors)
                TestAssert.True(Math.Abs(anchor.AnchorConnectorX - anchorRow.GetProperty("FirstAnchorX").GetDouble()) < 1d &&
                    Math.Abs(anchor.AnchorY - anchorRow.GetProperty("FirstAnchorY").GetDouble()) < 1d,
                    $"The first structural connector retains its independent source frame: {id}/{anchor.AnchorConnectorX}/{anchor.AnchorY}.");
            string stroke = anchorRow.GetProperty("StrokeColor").GetString()!;
            AssertCellConnectorStroke(page, anchor, stroke);
            if (compareOfficeAnchors && id == "table-math-revision-cell-ins")
            {
                // Discard the line strokes while keeping the filled/stroked
                // balloon outline and its color, as in the retained mutation.
                var discarded = page with { Content = Regex.Replace(page.Content,
                    @"(?m)^([-\d.]+ [-\d.]+ m [-\d.]+ [-\d.]+ l )S(?=\r?$)", "${1}n") };
                TestAssert.True(discarded.Content != page.Content, "The control discards standalone strokes.");
                TestAssert.Contains(stroke[3..].Replace(',', ' ') + " RG", discarded.Content);
                TestAssert.Throws<InvalidOperationException>(() => AssertCellConnectorStroke(discarded, anchor, stroke));
            }
            // These checks cover content and first-source attachment. Raw Word
            // counts still expose the separate same-author range coalescing gap.
        }
    }

    private static void AssertCellConnectorStroke(PdfPage page, DocxMarkupBalloonPlacementSnapshot anchor, string strokeToken)
    {
        var rgb = strokeToken[3..].Split(',').Select(component =>
            (byte)Math.Round(double.Parse(component, CultureInfo.InvariantCulture) * 255)).ToArray();
        var color = new RgbColor(rgb[0], rgb[1], rgb[2]);
        var strokes = PptxLinePointStyleTests.ReadStrokeSegments(page)
            .Where(segment => segment.Color == color && segment.Operator == "l" && segment.Opacity > 0d && segment.Width > 0d)
            .ToArray();
        TestAssert.True(strokes.Any(segment => At(segment.Start, anchor.AnchorConnectorX, anchor.AnchorY) &&
            At(segment.End, anchor.BalloonConnectorX, anchor.AnchorY)), "The expected type color paints the source connector segment.");
        double edgeX = anchor.Side == "Left" ? anchor.X + anchor.Width : anchor.X;
        TestAssert.True(strokes.Any(segment => At(segment.Start, anchor.BalloonConnectorX, anchor.AnchorY) &&
            Near(segment.End.X, edgeX) && segment.End.Y > anchor.Y && segment.End.Y < anchor.Y + anchor.Height),
            "The second painted segment reaches the adjacent balloon edge.");

        static bool Near(double a, double b) => Math.Abs(a - b) < .01d;
        static bool At((double X, double Y) point, double x, double y) => Near(point.X, x) && Near(point.Y, y);
    }
}
