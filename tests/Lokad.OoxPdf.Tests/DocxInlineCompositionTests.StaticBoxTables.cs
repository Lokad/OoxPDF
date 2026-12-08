using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxFixedStaticTextBoxVerticalAnchorMovesTableInkAndDestinationTogether()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var top = Render("t");
            var center = Render("ctr");
            var bottom = Render("b");
            TestAssert.Equal(top.Height, center.Height);
            TestAssert.Equal(top.Height, bottom.Height);
            TestAssert.Equal(top.Backing, center.Backing);
            TestAssert.Equal(top.Backing, bottom.Backing);
            double remaining = 100d - 7.2d - top.Height;
            TestAssert.True(remaining > 0d, "The authored frame leaves space below its measured table and terminal paragraph.");
            double printedRemaining = remaining * (top.Backing.Height / 100d);
            Close(printedRemaining / 2d, top.Y - center.Y);
            Close(printedRemaining, top.Y - bottom.Y);
            Close(top.Y - center.Y, top.DestinationY - center.DestinationY);
            Close(top.Y - bottom.Y, top.DestinationY - bottom.DestinationY);

            (double Height, double Y, double DestinationY, PdfRectangle Backing) Render(string alignment)
            {
                var source = ReadMutation("StaticDeclaredFrames/static-box-table-header", mode, false, false, (xml, w, _) =>
                {
                    XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
                    XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
                    XNamespace wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
                    var box = xml.Descendants(wp + "inline").Single();
                    box.Name = wp + "anchor";
                    var extent = box.Element(wp + "extent")!;
                    extent.SetAttributeValue("cy", "1270000");
                    extent.AddBeforeSelf(Position("positionH", 30), Position("positionV", 20));
                    extent.AddAfterSelf(new XElement(wp + "wrapNone"));
                    var properties = box.Descendants(wps + "bodyPr").Single();
                    properties.SetAttributeValue("anchor", alignment);
                    properties.SetAttributeValue("tIns", "45720");
                    properties.SetAttributeValue("bIns", "45720");
                    properties.Add(new XElement(a + "noAutofit"));
                    var shape = box.Descendants(wps + "spPr").Single();
                    shape.Elements().Where(child => child.Name == a + "ln" || child.Name == a + "noFill" || child.Name == a + "solidFill").Remove();
                    shape.Add(new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", "C2D4E6"))));
                    var story = box.Descendants(w + "txbxContent").Single();
                    story.Elements(w + "p").Remove();
                    // The authored empty line supplies the same final-table mark as the aligned boxes.
                    if (alignment == "t") story.Add(new XElement(w + "p"));

                    XElement Position(string axis, int offset) => new(wp + axis, new XAttribute("relativeFrom", "page"),
                        new XElement(wp + "posOffset", offset * 12700));
                }, "word/static-inline-ordinary-header-box.xml");
                var snapshot = renderer.InspectLayout(source).StaticFloatingDrawings.Single();
                var page = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
                var text = PortableRenderingTests.ReadPaintedSourceLabel(page, "BOX TABLE NORTH")[0];
                var destination = page.Annotations.Single(link => link.Destination.HasValue).Destination!.Value;
                TestAssert.Equal(0, destination.PageIndex);
                var fill = DocxParagraphShadingTests.ReadRectangles(page.Content).Single(rect => rect.Color == "C2D4E6");
                return (snapshot.TextBoxContentHeight, text.Origin.Y, destination.Top!.Value, new PdfRectangle(fill.X, fill.Y, fill.Width, fill.Height));
            }
        }

        static void Close(double expected, double observed) => TestAssert.True(Math.Abs(expected - observed) < .004d,
            $"Expected {expected}pt, observed {observed}pt.");
    }

    public static void DocxStaticBoxTablesKeepPaintAndNavigationInsideTheirContainer()
    {
        using var cases = ReadStaticBoxTableCases();
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (var row in cases.RootElement.EnumerateArray())
        foreach (var mode in Enum.GetValues<OoxPdfDocxMarkupMode>())
            CheckStaticBoxTablePaint(RenderStaticBoxTable(row, mode, resolver), row.GetProperty("Id").GetString() + "/" + mode);
    }

    public static void DocxStaticBoxTablesResolveRangeBookmarksOnPaintedRows()
    {
        using var cases = ReadStaticBoxTableCases();
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (var row in cases.RootElement.EnumerateArray())
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            string context = row.GetProperty("Id").GetString() + "/" + mode;
            PdfPage Render(bool range) => RenderStaticBoxTable(row, mode, resolver, (xml, w, _) =>
            {
                var box = xml.Descendants(w + "txbxContent").Single();
                var table = box.Elements(w + "tbl").Single();
                var cell = table.Elements(w + "tr").First().Elements(w + "tc").First();
                var cellProperties = cell.Element(w + "tcPr");
                if (cellProperties is null)
                {
                    cellProperties = new XElement(w + "tcPr");
                    cell.AddFirst(cellProperties);
                }
                cellProperties.Element(w + "shd")?.Remove();
                cellProperties.Add(new XElement(w + "shd", new XAttribute(w + "fill", "CC9944")));
                if (!range) return;
                var start = box.Descendants(w + "bookmarkStart").Single();
                var end = box.Descendants(w + "bookmarkEnd").Single();
                start.Remove();
                end.Remove();
                table.AddBeforeSelf(start);
                table.AddAfterSelf(end);
            });

            var paragraph = Render(range: false);
            var range = Render(range: true);
            TestAssert.True(paragraph.Content == range.Content, "Moving the bookmark keeps the same paint: " + context);
            var previousLink = paragraph.Annotations.Single(link => link.Destination.HasValue);
            var rangeLinks = range.Annotations.Where(link => link.Destination.HasValue).ToArray();
            TestAssert.True(rangeLinks.Length == 1, "The table range must retain its incoming link: " + context);
            var restoredLink = rangeLinks[0];
            TestAssert.Equal((previousLink.X, previousLink.Y, previousLink.Width, previousLink.Height),
                (restoredLink.X, restoredLink.Y, restoredLink.Width, restoredLink.Height));
            var destination = restoredLink.Destination!.Value;
            var fill = DocxParagraphShadingTests.ReadRectangles(range.Content).Single(rect => rect.Color == "CC9944");
            TestAssert.True(destination.PageIndex == 0 && destination.Left is double x && destination.Top is double y &&
                Math.Abs(x - fill.X) < .001d && Math.Abs(y - fill.Y - fill.Height) < .001d,
                "The boxed table bookmark follows the painted first-row corner: " + context);
        }
    }

    public static void DocxStaticBoxTablesKeepIndependentWordVerticalOrigins()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent static-box table origins use installed Windows fonts.");
        using var cases = ReadStaticBoxTableCases();
        using var golden = JsonDocument.Parse(File.ReadAllText(StaticBoxTablePath("static-box-tables-office.json")));
        foreach (var gold in golden.RootElement.GetProperty("Rows").EnumerateArray())
        {
            var row = cases.RootElement.EnumerateArray().Single(item =>
                item.GetProperty("Id").GetString() == gold.GetProperty("Id").GetString());
            TestAssert.Equal(row.GetProperty("Sha256").GetString(), gold.GetProperty("InputSha256").GetString());
            var mode = gold.GetProperty("Mode").GetString() == "final-preserve"
                ? OoxPdfDocxMarkupMode.Final : OoxPdfDocxMarkupMode.AllMarkup;
            var page = RenderStaticBoxTable(row, mode, null);
            CheckStaticBoxTablePaint(page, row.GetProperty("Id").GetString() + "/" + mode);
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true).ToArray();
            foreach (var anchor in gold.GetProperty("WordTextOrigins").EnumerateArray())
            {
                var actual = shows.Single(show => show.Text.Trim() == anchor.GetProperty("Text").GetString());
                TestAssert.True(Math.Abs(page.Height - actual.Y - anchor.GetProperty("Y").GetDouble()) < 1d,
                    "The complete static table retains its independent Word vertical origin.");
            }
            var math = shows.Where(show => show.Text.Trim().Length != 0 && page.Fonts.Any(font =>
                font.ResourceName.StartsWith("Eq", StringComparison.Ordinal) && ReferenceEquals(font.Font, show.Font))).ToArray();
            var native = gold.GetProperty("WordMath").EnumerateArray().ToArray();
            TestAssert.Equal(native.Length, math.Length);
            for (int i = 0; i < math.Length; i++)
            {
                TestAssert.Equal(native[i].GetProperty("Text").GetString(), math[i].Text.Normalize(NormalizationForm.FormKC));
                TestAssert.True(Math.Abs(page.Height - math[i].Y - native[i].GetProperty("Y").GetDouble()) < 1d,
                    "Mathematical children share the same independently measured vertical frame.");
            }
        }
    }

    public static void DocxStaticBoxTablesPreserveSourcePreparationAndCancellation()
    {
        using var cases = ReadStaticBoxTableCases();
        foreach (var row in cases.RootElement.EnumerateArray())
        {
            var document = ReadStaticBoxTableSource(row, OoxPdfDocxMarkupMode.Final);
            var expected = new HashSet<DocxEquation>(DocxBlockTraversal.EnumerateSourceParagraphs(document)
                .SelectMany(paragraph => paragraph.InlineTextBoxes)
                .SelectMany(box => DocxBlockTraversal.EnumerateBodyParagraphs(box.BodyElements))
                .SelectMany(paragraph => paragraph.Equations), ReferenceEqualityComparer.Instance);
            var actual = DocxTests.EnumerateInlineBoxMathCandidates(document, default)
                .SelectMany(paragraph => DocxMathParagraphPolicy.GetPreparationEquations(paragraph)).ToArray();
            TestAssert.Equal(1, expected.Count);
            TestAssert.Equal(1, actual.Length);
            TestAssert.True(ReferenceEquals(expected.Single(), actual[0]), "Table preparation retains its actual boxed equation owner.");
            using var canceled = new CancellationTokenSource(); canceled.Cancel();
            TestAssert.Throws<OperationCanceledException>(() => new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true),
                    OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .RenderPagesAsync(document, null, canceled.Token).ToBlockingEnumerable().ToArray());
        }
    }

    internal static void CheckContainedTablePrintedBaselines()
    {
        using var cases = ReadStaticBoxTableCases();
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        var source = cases.RootElement.EnumerateArray().Single(row => row.GetProperty("Id").GetString() == "static-box-table-body");
        (double Depth, double Width) Frame(OoxPdfDocxMarkupMode mode)
        {
            var page = RenderStaticBoxTable(source, mode, resolver);
            CheckStaticBoxTablePaint(page, mode.ToString());
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true).ToArray();
            var box = Regex.Matches(page.Content, @"([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) re\s+S")
                .Select(match => Enumerable.Range(1, 4).Select(i => double.Parse(match.Groups[i].Value, CultureInfo.InvariantCulture)).ToArray())
                .Single(rect => rect[2] > 100d && rect[3] > 30d);
            return (box[1] + box[3] - shows.Single(show => show.Text.Trim() == "BOX TABLE NORTH").Y, box[2]);
        }
        var final = Frame(OoxPdfDocxMarkupMode.Final);
        var review = Frame(OoxPdfDocxMarkupMode.AllMarkup);
        double scale = review.Width / final.Width;
        TestAssert.True(scale > 0d && scale < 1d && Math.Abs(review.Depth - final.Depth * scale) < .05d,
            $"The first legacy inset follows the printed frame: final={final.Depth}, review={review.Depth}, scale={scale}.");
    }

    private static PdfPage RenderStaticBoxTable(JsonElement row, OoxPdfDocxMarkupMode mode, IFontResolver? resolver,
        Action<XDocument, XNamespace, XNamespace>? change = null)
    {
        var geometry = mode == OoxPdfDocxMarkupMode.AllMarkup
            ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout;
        return new DocxRenderer(resolver, mode, geometry)
            .RenderPagesAsync(ReadStaticBoxTableSource(row, mode, change), null, default).ToBlockingEnumerable().Single();
    }

    private static void CheckStaticBoxTablePaint(PdfPage page, string context)
    {
        var outlines = Regex.Matches(page.Content, @"([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) re\s+S")
            .Select(match => Enumerable.Range(1, 4).Select(i => double.Parse(match.Groups[i].Value, CultureInfo.InvariantCulture)).ToArray())
            .Where(rect => rect[2] > 100d && rect[3] > 30d).ToArray();
        TestAssert.Equal(1, outlines.Length);
        var box = outlines[0];
        bool Inside(double x, double y) => x >= box[0] - .01d && x <= box[0] + box[2] + .01d &&
            y >= box[1] - .01d && y <= box[1] + box[3] + .01d;
        var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true).ToArray();
        foreach (string label in new[] { "BOX TABLE NORTH", "BOX TABLE SOUTH" })
        {
            var show = shows.Single(item => item.Text.Trim() == label);
            TestAssert.True(Inside(show.X, show.Y), "Table text must paint inside its containing box clip: " + label);
        }
        var math = shows.Where(show => show.Text.Trim().Length != 0 && page.Fonts.Any(font =>
            font.ResourceName.StartsWith("Eq", StringComparison.Ordinal) && ReferenceEquals(font.Font, show.Font))).ToArray();
        TestAssert.Equal("x+2y", string.Concat(math.Select(show => show.Text)).Normalize(NormalizationForm.FormKC));
        TestAssert.True(math.All(show => Inside(show.X, show.Y)), "All mathematical glyph origins remain inside the box clip.");
        var link = page.Annotations.Single(annotation => annotation.Uri == "https://example.invalid/static-box-table");
        TestAssert.True(Inside(link.X, link.Y) && Inside(link.X + link.Width, link.Y + link.Height),
            "The source link follows the painted table rather than the body emission origin.");
        var destination = page.Annotations.Single(annotation => annotation.Destination.HasValue).Destination!.Value;
        var target = shows.Single(show => show.Text.Trim() == "BOX TABLE NORTH");
        // A viewport can include ascender/context space above the box. Its top
        // must reveal the painted target, rather than hide it below the viewport.
        TestAssert.True(destination.PageIndex == 0 && destination.Left is double x &&
            x >= box[0] && x <= box[0] + box[2] && destination.Top is double y && y >= target.Y && y <= page.Height,
            "The table bookmark viewport must reveal the painted target: " + context +
            "; destination=" + destination + "; box=" + string.Join(",", box));
    }

    private static DocxDocument ReadStaticBoxTableSource(JsonElement row, OoxPdfDocxMarkupMode mode,
        Action<XDocument, XNamespace, XNamespace>? change = null)
    {
        string id = row.GetProperty("Id").GetString()!;
        TestAssert.Equal(row.GetProperty("Sha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(StaticBoxTablePath(id + ".docx")))));
        return ReadMutation("InlineBoxMath/" + id, mode, false, false, change, partOverride: row.GetProperty("MathPart").GetString());
    }

    private static JsonDocument ReadStaticBoxTableCases() => JsonDocument.Parse(File.ReadAllText(StaticBoxTablePath("static-box-tables.json")));
    private static string StaticBoxTablePath(string name) => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
        "..", "..", "..", "Cases", "InlineBoxMath", name));
}
