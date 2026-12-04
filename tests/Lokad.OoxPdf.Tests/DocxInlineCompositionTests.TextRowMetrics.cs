using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxOrderedTextRowsRetainLocalFontMetricsAndPages()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var control = RenderTextRowMetrics("plain", "ordinary", mode);
            TestAssert.Equal(1, control.Length);
            foreach (string content in new[] { "picture", "math", "mixed" })
            {
                var actual = RenderTextRowMetrics(content, "ordinary", mode);
                TestAssert.Equal(1, actual.Length);
                AssertTextRowOwnersAndPitches(control, actual);
                TestAssert.Equal(content is "picture" or "mixed" ? 1 : 0,
                    actual.Sum(page => Regex.Matches(page.Content, @"/\w+\s+Do\b").Count));
                string math = string.Concat(actual.SelectMany(page => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true)
                    .Where(show => page.Fonts.Any(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal) &&
                        ReferenceEquals(font.Font, show.Font)))).Select(show => show.Text));
                TestAssert.Equal(content is "math" or "mixed" ? "x" : "", math.Normalize(System.Text.NormalizationForm.FormKC));
            }
        }
    }

    public static void DocxOrderedTextRowsShareKeepAndWidowAdmission()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (string admission in new[] { "keepLines", "keepNext", "widow" })
        {
            var control = RenderTextRowMetrics("plain", admission, mode);
            var actual = RenderTextRowMetrics("picture", admission, mode);
            TestAssert.Equal(admission == "keepLines" ? 1 : 2, actual.Length);
            TestAssert.Equal(control.Length, actual.Length);
            AssertTextRowOwnersAndPitches(control, actual);
            int headingPage = Array.FindIndex(actual, page => DocxPageFootnoteNumberingTests.DecodeText(page).Contains("Large heading", StringComparison.Ordinal));
            TestAssert.Equal(admission == "keepNext" ? 1 : 0, headingPage);
            TestAssert.Equal(1, actual.Sum(page => Regex.Matches(page.Content, @"/\w+\s+Do\b").Count));
            if (admission == "keepNext")
                TestAssert.True(DocxPageFootnoteNumberingTests.DecodeText(actual[1]).Contains("Afterword", StringComparison.Ordinal),
                    "The kept heading and its following paragraph occupy the same admitted page.");
        }
    }

    public static void DocxOrderedOverheightPictureRetainsFittingSiblingEquations()
    {
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (bool jpeg in new[] { false, true })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            PdfPage fitting = Render(height: 18, separate: false).Single();
            AssertSiblingFractions(fitting, 2);
            TestAssert.Equal(18f, ReadSiblingPicture(fitting).Transform.M22);
            string expectedFilter = jpeg ? "/DCTDecode" : "/FlateDecode";
            TestAssert.Equal(expectedFilter, fitting.Images.Single().Image.Filter);

            PdfPage[] separate = Render(height: 668, separate: true);
            PdfPage[] packed = Render(height: 668, separate: false);
            TestAssert.Equal(3, separate.Length);
            TestAssert.Equal(separate.Length, packed.Length);
            foreach (var pages in new[] { separate, packed })
            {
                TestAssert.Contains("Leading equation:", DocxPageFootnoteNumberingTests.DecodeText(pages[0]));
                TestAssert.Contains("Following equation:", DocxPageFootnoteNumberingTests.DecodeText(pages[2]));
                AssertSiblingFractions(pages[0], 1);
                AssertSiblingFractions(pages[1], 0);
                AssertSiblingFractions(pages[2], 1);
                TestAssert.Equal(expectedFilter, pages.SelectMany(page => page.Images).Single().Image.Filter);
            }
            var picture = ReadSiblingPicture(packed[1]);
            TestAssert.Equal(ReadSiblingPicture(separate[1]).Transform, picture.Transform);
            TestAssert.Equal(36f, picture.Transform.M11);
            TestAssert.Equal(668f, picture.Transform.M22);
            TestAssert.True(picture.Transform.M32 >= 0d && picture.Transform.M32 + picture.Transform.M22 <= packed[1].Height,
                "The image retains its authored height and stays inside the physical page.");

            PdfPage[] Render(int height, bool separate) =>
                RenderSiblingEquationPicture(renderer, mode, (36, height), separate, jpeg ? UseJpeg : null);
        }

        static void UseJpeg(ZipArchive zip)
        {
            const string imagePart = "word/media/trend.png";
            zip.GetEntry(imagePart)!.Delete();
            using (var image = zip.CreateEntry(imagePart).Open())
                image.Write(TestFixtures.CreateGrayscaleBaselineJpeg());

            EditPart(zip, "[Content_Types].xml", types =>
                types.Add(new XElement(types.Name.Namespace + "Override",
                    new XAttribute("PartName", "/" + imagePart), new XAttribute("ContentType", "image/jpeg"))));
        }
    }

    public static void DocxOrderedOverwidthPictureRetainsFittingSiblingEquations()
    {
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            PdfPage separate = RenderSiblingEquationPicture(renderer, mode, (500, 18), separate: true).Single();
            PdfPage packed = RenderSiblingEquationPicture(renderer, mode, (500, 18), separate: false).Single();
            foreach (PdfPage page in new[] { separate, packed })
            {
                string text = DocxPageFootnoteNumberingTests.DecodeText(page);
                TestAssert.Contains("Leading equation:", text);
                TestAssert.Contains("Following equation:", text);
                AssertSiblingFractions(page, 2);
                TestAssert.Equal("/FlateDecode", page.Images.Single().Image.Filter);
                var picture = ReadSiblingPicture(page);
                TestAssert.Equal(468f, picture.Transform.M11);
                TestAssert.Equal(16.848f, picture.Transform.M22);
            }
        }
    }

    private static PdfPage[] RenderSiblingEquationPicture(DocxRenderer renderer, OoxPdfDocxMarkupMode mode,
        (int Width, int Height) size, bool separate, Action<ZipArchive>? packageChange = null)
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        var document = ReadMutation("CompositionProbes/composed-static-svg-report", mode, false, false, (xml, w, m) =>
        {
            XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            var body = xml.Root!.Element(w + "body")!;
            var section = body.Element(w + "sectPr")!;
            var fraction = body.Descendants(m + "oMath").First();
            var imageRun = body.Descendants(w + "r").Single(run => run.Element(w + "drawing") is not null);
            foreach (var extent in imageRun.Descendants(wp + "extent").Concat(imageRun.Descendants(a + "ext")))
            {
                extent.SetAttributeValue("cx", size.Width * 12700);
                extent.SetAttributeValue("cy", size.Height * 12700);
            }
            XElement[][] lines = [[Text("Leading equation: "), fraction], [imageRun], [Text("Following equation: "), new XElement(fraction)]];
            if (separate) body.ReplaceNodes(lines.Select(line => new XElement(w + "p", line)), section);
            else body.ReplaceNodes(new XElement(w + "p", lines[0], Break(), lines[1], Break(), lines[2]), section);

            XElement Text(string text) => new(w + "r",
                new XElement(w + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text));
            XElement Break() => new(w + "r", new XElement(w + "br"));
        }, diagnosticSink: diagnostics.Add, packageChange: packageChange);
        var pages = renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
            "An oversized standalone picture leaves the fitting fractions on adjacent lines supported.");
        return pages;
    }

    private static DocxNoteClippingTests.PhysicalPaintFrame ReadSiblingPicture(PdfPage page) =>
        DocxNoteClippingTests.ReadPhysicalPaintFrames(page).Single(frame => frame.Block.EndsWith(" Do", StringComparison.Ordinal));

    private static void AssertSiblingFractions(PdfPage page, int count)
    {
        string glyphs = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true,
            honorActualText: false, fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal))
            .Select(show => show.Text)).Normalize(NormalizationForm.FormKC);
        TestAssert.Equal(count, glyphs.Split("x+2y", StringSplitOptions.None).Length - 1);
        int rules = DocxNoteClippingTests.ReadPhysicalPaintFrames(page, includeVisibleFills: true).Count(frame =>
        {
            if (!frame.Block.EndsWith(" re f", StringComparison.Ordinal) || frame.Transform.M31 <= 0f) return false;
            string[] fields = frame.Block.Split(' ');
            double height = double.Parse(fields[3], CultureInfo.InvariantCulture) * frame.Transform.M22;
            double width = double.Parse(fields[2], CultureInfo.InvariantCulture) * frame.Transform.M11;
            return width is > 8d and < 60d && height is > 0d and < 2d;
        });
        TestAssert.Equal(count, rules);
    }

    private static void AssertTextRowOwnersAndPitches(PdfPage[] control, PdfPage[] actual)
    {
        (int Page, double Y) Find(PdfPage[] pages, string text)
        {
            var matches = pages.SelectMany((page, index) => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page)
                .GroupBy(show => show.Y).Where(group => string.Concat(group.Select(show => show.Text)).Trim() == text)
                .Select(group => (Page: index, Y: group.Key))).ToArray();
            TestAssert.Equal(1, matches.Length);
            return matches[0];
        }
        var previousControl = Find(control, "Small row 01");
        var previousActual = Find(actual, "Small row 01");
        TestAssert.Equal(previousControl.Page, previousActual.Page);
        for (int row = 2; row <= 7; row++)
        {
            var expected = Find(control, $"Small row {row:00}");
            var observed = Find(actual, $"Small row {row:00}");
            TestAssert.Equal(expected.Page, observed.Page);
            if (expected.Page == previousControl.Page)
                TestAssert.True(Math.Abs((expected.Y - previousControl.Y) - (observed.Y - previousActual.Y)) < .001d,
                    "Text-only rows retain ordinary run-local pitch independently of their paragraph's object row.");
            previousControl = expected; previousActual = observed;
        }
    }

    private static PdfPage[] RenderTextRowMetrics(string content, string admission, OoxPdfDocxMarkupMode mode)
    {
        var document = ReadTextRowMetrics(content, admission, mode);
        return RenderTextRowMetricDocument(document, mode);
    }

    private static DocxDocument ReadTextRowMetrics(string content, string admission, OoxPdfDocxMarkupMode mode,
        Action<XDocument, XNamespace, XNamespace>? change = null,
        Action<System.IO.Compression.ZipArchive>? packageChange = null)
    {
        return ReadMutation("Composition/report", mode, false, false, (xml, w, m) =>
        {
            var drawing = new XElement(xml.Descendants(w + "drawing").First());
            foreach (var extent in drawing.Descendants().Where(node => node.Name.LocalName is "extent" or "ext"))
                if (extent.Attribute("cx") is not null)
                { extent.SetAttributeValue("cx", "76200"); extent.SetAttributeValue("cy", "76200"); }
            XElement Run(string text, int size) => new(w + "r", new XElement(w + "rPr",
                new XElement(w + "rFonts", new XAttribute(w + "ascii", "DejaVu Sans"), new XAttribute(w + "hAnsi", "DejaVu Sans")),
                new XElement(w + "sz", new XAttribute(w + "val", size * 2))), new XElement(w + "t", text));
            XElement Spacing(int line, string rule) => new(w + "spacing", new XAttribute(w + "before", "0"),
                new XAttribute(w + "after", "0"), new XAttribute(w + "line", line), new XAttribute(w + "lineRule", rule));
            var body = xml.Root!.Element(w + "body")!; body.RemoveNodes();
            int filler = admission switch { "keepLines" => 1600, "keepNext" => 2000, "widow" => 3000, _ => 0 };
            if (filler != 0) body.Add(new XElement(w + "p", new XElement(w + "pPr", Spacing(filler, "exact")), Run("FILLER", 11)));
            var properties = new XElement(w + "pPr", Spacing(240, "auto"),
                new XElement(w + "widowControl", new XAttribute(w + "val", admission == "widow" ? "1" : "0")));
            if (admission is "keepLines" or "keepNext") properties.Add(new XElement(w + admission));
            var paragraph = new XElement(w + "p", properties, Run("Large heading", 36));
            if (content is "picture" or "mixed") paragraph.Add(new XElement(w + "r", drawing));
            if (content is "math" or "mixed") paragraph.Add(new XElement(m + "oMath", new XElement(m + "r", new XElement(m + "t", "x"))));
            for (int row = 1; row <= 7; row++)
                paragraph.Add(new XElement(w + "r", new XElement(w + "br")), Run($"Small row {row:00}", 11));
            body.Add(paragraph);
            if (admission == "keepNext") body.Add(new XElement(w + "p", new XElement(w + "pPr", Spacing(240, "auto")), Run("Afterword", 11)));
            body.Add(new XElement(w + "sectPr", new XElement(w + "pgSz", new XAttribute(w + "w", "7200"), new XAttribute(w + "h", "5200")),
                new XElement(w + "pgMar", new XAttribute(w + "top", "400"), new XAttribute(w + "bottom", "400"),
                    new XAttribute(w + "left", "400"), new XAttribute(w + "right", "400"), new XAttribute(w + "header", "0"),
                    new XAttribute(w + "footer", "0"), new XAttribute(w + "gutter", "0"))));
            change?.Invoke(xml, w, m);
        }, packageChange: packageChange);
    }

    private static PdfPage[] RenderTextRowMetricDocument(DocxDocument document, OoxPdfDocxMarkupMode mode) =>
        new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
            mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
            .RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
}
