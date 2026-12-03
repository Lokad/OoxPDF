using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxStyleSeparatorPreservesComposedBodyPages()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            const string fixture = "Composition/composed-inline-frame-total-count";
            var ordinary = ReadMutation(fixture, mode, false, false);
            var separated = ReadSplit(vanish: true, specVanish: true);
            var source = InlineReportParagraph(ordinary);
            var joined = InlineReportParagraph(separated);
            TestAssert.Equal(2, joined.Equations.Count);
            TestAssert.Equal(source.Images.Count, joined.Images.Count);
            TestAssert.Equal(source.InlineTextBoxes.Count, joined.InlineTextBoxes.Count);
            TestAssert.True(!joined.HasDeletedParagraphMark && joined.ConsumedParagraphMarks.Count == 0,
                "A hidden style separator does not acquire deleted-mark provenance.");
            TestAssert.Contains("after equation.", string.Concat(joined.Runs.Select(run => run.Text)));

            var renderer = MathContentControlRenderer(mode);
            var expected = renderer.RenderPagesAsync(ordinary, null, default).ToBlockingEnumerable().ToArray();
            var actual = renderer.RenderPagesAsync(separated, null, default).ToBlockingEnumerable().ToArray();
            AssertMathContentControlPages(expected, actual);

            foreach (var independent in new[] { ReadSplit(true, false), ReadSplit(false, true),
                ReadSplit(true, true, "jc"), ReadSplit(true, true, "pageBreakBefore") })
            {
                TestAssert.Equal(ordinary.BodyElements.OfType<DocxParagraphElement>().Count() + 1,
                    independent.BodyElements.OfType<DocxParagraphElement>().Count());
            }

            DocxDocument ReadSplit(bool vanish, bool specVanish, string? trailingProperty = null) =>
                ReadMutation(fixture, mode, false, false, (xml, w, _) =>
                {
                    var first = xml.Root!.Element(w + "body")!.Elements(w + "p").Single(paragraph =>
                        paragraph.Elements(w + "r").Any(run => (string?)run.Element(w + "t") == "Before inline "));
                    var suffix = first.Elements(w + "r").Single(run => (string?)run.Element(w + "t") == " after equation.");
                    var second = SplitAtStyleSeparator(first, suffix, w, vanish, specVanish);
                    if (trailingProperty is not null)
                        second.AddFirst(new XElement(w + "pPr", new XElement(w + trailingProperty,
                            new XAttribute(w + "val", trailingProperty == "jc" ? "center" : "1"))));
                });
        }

        static DocxParagraph InlineReportParagraph(DocxDocument document) =>
            document.BodyElements.OfType<DocxParagraphElement>().Select(element => element.Paragraph)
                .Single(paragraph => paragraph.Runs.Any(run => run.Text == "Before inline "));
    }

    public static void DocxStyleSeparatorPreservesComposedFooters()
    {
        foreach (var (fixture, label, insideCell) in new[]
        {
            ("Composition/composed-static-cell-report", " after formula.", true),
            ("Composition/composed-inline-frame-total-count", " after equation.", false)
        })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var original = Paint(ReadMutation(fixture, mode, false, false));
            AssertMathContentControlPages(original, Paint(ReadSplit(true)));
            TestAssert.True(original[0].Content != Paint(ReadSplit(false))[0].Content,
                "An ordinary break changes the composed footer's placement.");

            Lokad.OoxPdf.Pdf.PdfPage[] Paint(DocxDocument source) =>
                renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();

            DocxDocument ReadSplit(bool specVanish) =>
                ReadMutation(fixture, mode, false, false, (xml, w, _) =>
                {
                    var first = xml.Descendants(w + "p").Single(paragraph =>
                        (paragraph.Parent?.Name == w + "tc") == insideCell &&
                        paragraph.Elements(w + "r").Any(run => (string?)run.Element(w + "t") == label));
                    var suffix = first.Elements(w + "r").Single(run => (string?)run.Element(w + "t") == label);
                    SplitAtStyleSeparator(first, suffix, w, vanish: specVanish, specVanish: specVanish);
                }, partOverride: "word/footer1.xml");
        }
    }

    private static XElement SplitAtStyleSeparator(XElement first, XElement suffix, XNamespace w, bool vanish, bool specVanish)
    {
        var moved = suffix.ElementsAfterSelf().Prepend(suffix).ToArray();
        foreach (var child in moved)
            child.Remove();
        var second = new XElement(w + "p", moved);
        first.AddAfterSelf(second);
        first.AddFirst(new XElement(w + "pPr", new XElement(w + "rPr",
            new XElement(w + "vanish", new XAttribute(w + "val", vanish ? "1" : "0")),
            new XElement(w + "specVanish", new XAttribute(w + "val", specVanish ? "1" : "0")))));
        return second;
    }

    public static void DocxPrintedParagraphAdmissionPreservesMeasuredFooterReserve()
    {
        foreach (double scale in new[] { .5d, .75d })
        foreach (double reserve in new[] { 0d, 10d, 20d })
        {
            var paragraphs = Enumerable.Range(0, 40).Select(_ => DocxTests.CreateDocxLayoutParagraph("Line", 10d, 10d)).ToArray();
            var document = new DocxDocument(300d, 200d, 20d, 20d, 20d, 20d, DocxPageSettings.Empty, [], [], [],
                paragraphs.Select(paragraph => (DocxBodyElement)new DocxParagraphElement(paragraph)).ToArray());
            var measurer = new DocxTests.FamilyWidthTextMeasurer();
            var printedMeasurer = new DocxRenderer.ScaledDocxTextMeasurer(measurer, scale, scale);
            var engine = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup, scale);
            DocxLayout measured = engine.Create(document, printedMeasurer, default, measurer);
            // Give each possible page the same measured footer edge.
            measured = measured with
            {
                Pages = Enumerable.Repeat(measured.Pages[0], paragraphs.Length).ToArray(),
                FooterContentTopByPage = Enumerable.Range(0, paragraphs.Length).ToDictionary(page => page, _ => 20d + reserve)
            };
            var layout = engine.Create(document, printedMeasurer, default, measurer, measured);
            // The160pt source body becomes80/120pt. A measured footer's10/20pt
            // reserve is already printed geometry, independent of that scale.
            double lowerEdge = 180d - 160d * scale + reserve;
            TestAssert.True(layout.Pages.SelectMany(page => page.Items.OfType<DocxTextLineLayout>())
                .All(line => line.BaselineY >= lowerEdge), "Printed paragraph baselines must clear the measured footer reserve.");
        }
    }

    public static void DocxComposedInlineFrameReportRetainsIndependentWordPagesAndContent()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent composed report geometry uses installed Windows fonts.");
        CheckComposedInlineFrameReport(null, independentWordGeometry: true);
    }

    public static void DocxCompoundTotalCountRetainsCompleteWordReportAndActualFieldValue()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent counted report geometry uses installed Windows fonts.");
        CheckComposedInlineFrameReport(null, independentWordGeometry: true, "composed-inline-frame-total-count-office.json");
    }

    public static void DocxPrintedBodyBoundaryRecoversNoteDesignCoordinates()
    {
        foreach (double scale in new[] { .5d, .75d, 1d })
        foreach (double headerDisplacement in new[] { 0d, 72d })
        {
            var frame = new DocxPrintedPageFrame(792d, scale);
            double offset = frame.BodyYOffset(640d + headerDisplacement, 2d);
            foreach (double noteY in new[] { 200d, 500d, 650d })
            {
                double bodyY = frame.MapY(noteY) + offset;
                TestAssert.True(Math.Abs(frame.UnmapY(bodyY - offset) - noteY) < .000001d,
                    "A body boundary and its note share the painter's document origin, including header displacement.");
            }
        }
    }

    internal static void CheckComposedInlineFrameReport(IFontResolver? resolver, bool independentWordGeometry,
        string goldFile = "composed-inline-frame-office.json")
    {
        string directory = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "Composition"));
        using var gold = JsonDocument.Parse(File.ReadAllText(Path.Combine(directory, goldFile)));
        foreach (var row in gold.RootElement.GetProperty("Rows").EnumerateArray())
        {
            string input = Path.Combine(directory, row.GetProperty("Id").GetString() + ".docx");
            TestAssert.Equal(row.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
            bool final = row.GetProperty("Mode").GetString() == "final-preserve";
            var mode = final ? OoxPdfDocxMarkupMode.Final : OoxPdfDocxMarkupMode.AllMarkup;
            var source = DocxTests.ReadDocx(input, mode);
            var diagnostics = new List<Diagnostics.OoxPdfDiagnostic>();
            var pages = new DocxRenderer(resolver, mode, final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup).RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
            var shows = pages.SelectMany((page, index) => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
                usePageCoordinates: true).Select(show => (Page: index + 1, Height: page.Height, Show: show))).ToArray();
            if (row.TryGetProperty("WordFieldGlyphs", out var fieldGlyphs))
            {
                TestAssert.Equal(1, source.BodyElements.OfType<DocxParagraphElement>().First().Paragraph.Runs
                    .Count(run => run.FieldKind == DocxFieldKind.NumPages));
                var title = shows.Where(item => item.Page == 1 && item.Show.Text.Contains("Quarterly operations report", StringComparison.Ordinal))
                    .OrderByDescending(item => item.Show.Size).First();
                string count = pages.Length.ToString(System.Globalization.CultureInfo.InvariantCulture);
                var fields = shows.Where(item => item.Page == title.Page && item.Show.Text.Trim() == count &&
                    Math.Abs(item.Show.Y - title.Show.Y) < .01d && Math.Abs(item.Show.Size - title.Show.Size) < .01d &&
                    item.Show.X > title.Show.X).ToArray();
                // Pinned regular fonts can paint synthetic bold twice. The
                // single source field still owns one baseline/style, as do lists.
                TestAssert.True(fields.Length != 0 && fields.Select(item => (item.Page, item.Show.Y, item.Show.Size)).Distinct().Count() == 1,
                    "The ordinary title owns one count row/style, including synthetic bold paint: " +
                    string.Join("; ", fields.Select(item => $"{item.Show.Text}@{item.Show.X},{item.Show.Y}/{item.Show.Size}")));
                var field = fields[0];
                if (independentWordGeometry)
                {
                    var anchor = fieldGlyphs[0];
                    TestAssert.Equal(anchor.GetProperty("Text").GetString(), count);
                    TestAssert.True(Math.Abs(field.Show.X - anchor.GetProperty("X").GetDouble()) < 1d &&
                        Math.Abs(field.Height - field.Show.Y - anchor.GetProperty("Y").GetDouble()) < 1d &&
                        Math.Abs(field.Show.Size - anchor.GetProperty("Size").GetDouble()) < .1d,
                        "The ordinary title field retains its independent Word value, origin and size.");
                }
            }
            var lines = shows.GroupBy(item => (item.Page, item.Show.Y)).Select(line =>
                (line.Key.Page, Y: line.First().Height - line.Key.Y, X: line.Min(item => item.Show.X),
                    Text: Regex.Replace(string.Concat(line.OrderBy(item => item.Show.X).Select(item => item.Show.Text))
                        .Normalize(NormalizationForm.FormKC), @"\s+", " ").Trim())).ToArray();
            string prose = string.Join(" ", lines.Select(line => line.Text));
            foreach (var text in row.GetProperty("ExpectedText").EnumerateArray())
                TestAssert.Contains(text.GetString()!, prose);
            TestAssert.Equal(0, diagnostics.Count(message => message.Id == "DOCX_UNSUPPORTED_EQUATION" && message.Fallback == "Ignored"));
            var boxes = lines.Where(line => line.Text.StartsWith("Inline box content.", StringComparison.Ordinal)).ToArray();
            TestAssert.Equal(2 * pages.Length + 1, boxes.Length);
            TestAssert.Equal(2 * pages.Length + 3, pages.Sum(page => page.Images.Count));
            TestAssert.True(boxes.All(line => line.Y > 0d && line.Y < pages[line.Page - 1].Height),
                "Every repeated static box and the body box must retain visible on-page text origins.");
            foreach (var anchor in row.GetProperty("WordBodyParagraphStarts").EnumerateArray())
            {
                var actual = lines.Single(line => line.Text.StartsWith(anchor.GetProperty("Text").GetString()!, StringComparison.Ordinal));
                if (independentWordGeometry) TestAssert.Equal(anchor.GetProperty("Page").GetInt32(), actual.Page);
            }
            var conclusion = lines.Single(line => line.Text.StartsWith("Review conclusion:", StringComparison.Ordinal));
            var note = lines.Single(line => line.Text.StartsWith("All quantities", StringComparison.Ordinal));
            TestAssert.Equal(conclusion.Page, note.Page);
            var rule = Regex.Matches(pages[note.Page - 1].Content,
                @"(?m)^0 g\r?\n(?<x>[-\d.]+) (?<y>[-\d.]+) (?<w>[-\d.]+) (?<h>[-\d.]+) re f")
                .Cast<Match>().Select(match => (X: Number(match, "x"), Y: Number(match, "y"),
                    Width: Number(match, "w"), Height: Number(match, "h")))
                .Single(rect => rect.Width > 50d && rect.Height < 2d);
            double scale = final ? 1d : DocxRenderer.ResolveWordCompatiblePrintScale(source,
                DocxMarkupContext.FromMode(mode, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup));
            double conclusionInkBottom = shows.Where(item => item.Page == conclusion.Page &&
                Math.Abs(item.Height - item.Show.Y - conclusion.Y) < .0001d)
                .SelectMany(item => OccupiedFooterInk(item.Show, scale)).Min();
            double noteInkTop = shows.Where(item => item.Page == note.Page &&
                Math.Abs(item.Height - item.Show.Y - note.Y) < .0001d)
                .SelectMany(item => OccupiedFooterInk(item.Show, scale)).Max();
            TestAssert.True(rule.Y + rule.Height < conclusionInkBottom && rule.Y > noteInkTop,
                "The endnote separator must occupy the clear gap between conclusion ink and note ink.");
            if (!independentWordGeometry) continue;
            TestAssert.Equal(row.GetProperty("WordPages").GetInt32(), pages.Length);
            var expectedRule = row.GetProperty("WordSeparatorRule");
            TestAssert.Equal(expectedRule.GetProperty("Page").GetInt32(), note.Page);
            double ruleTop = pages[note.Page - 1].Height - rule.Y - rule.Height;
            var expectedConclusion = row.GetProperty("WordProseAnchorGroups").EnumerateArray()
                .Single(group => group.GetProperty("Text").GetString() == "Review conclusion:")
                .GetProperty("Occurrences")[0];
            double expectedGap = expectedRule.GetProperty("Rect")[1].GetDouble() - expectedConclusion.GetProperty("Y").GetDouble();
            // This contract measures note seating relative to its body owner.
            // The separate absolute Word geometry report retains body drift.
            TestAssert.True(Math.Abs(ruleTop - conclusion.Y - expectedGap) < 1d,
                "The separator retains its independent one-point Word gap after the conclusion.");
            foreach (var anchor in row.GetProperty("WordProseAnchorGroups")[0].GetProperty("Occurrences").EnumerateArray())
                TestAssert.Equal(1, boxes.Count(line => line.Page == anchor.GetProperty("Page").GetInt32() &&
                    Math.Abs(line.X - anchor.GetProperty("X").GetDouble()) < 1d && Math.Abs(line.Y - anchor.GetProperty("Y").GetDouble()) < 1d));
            var nativeMath = shows.Where(item => item.Show.Font.Font.FamilyName.Replace(" ", string.Empty, StringComparison.Ordinal)
                .Contains("CambriaMath", StringComparison.OrdinalIgnoreCase)).SelectMany(item => item.Show.Text
                    .Normalize(NormalizationForm.FormKC).Where(character => !char.IsWhiteSpace(character))
                    .Select(character => (item.Page, Text: character.ToString()))).OrderBy(item => item.Page).ThenBy(item => item.Text, StringComparer.Ordinal).ToArray();
            var wordMath = row.GetProperty("WordMathAnchors").EnumerateArray().Select(anchor =>
                (Page: anchor.GetProperty("Page").GetInt32(), Text: anchor.GetProperty("Text").GetString()!))
                .OrderBy(item => item.Page).ThenBy(item => item.Text, StringComparer.Ordinal).ToArray();
            TestAssert.True(nativeMath.SequenceEqual(wordMath), "Per-page mathematical content retains the independent Word glyph multiset.");
        }

        static double Number(Match match, string group) => double.Parse(match.Groups[group].Value,
            System.Globalization.CultureInfo.InvariantCulture);
    }
}
