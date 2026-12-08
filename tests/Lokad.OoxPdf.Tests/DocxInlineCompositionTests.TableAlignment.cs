using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxContainerTableGridsAlignWholeTablesInBodyAndHeader()
    {
        // A 595.3pt sheet with 72pt margins and a 180pt table places the
        // centered grid at 207.65pt and the right-aligned grid at 343.3pt.
        foreach (var (fixture, part, alignment, expectedLeft) in new[]
        {
            ("body-zero", "word/document.xml", "center", 207.65d),
            ("header-zero", "word/static-inline-ordinary-header-box.xml", "right", 343.3d)
        })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            DocxDocument Source(string? value, int leftIndent) => ReadMutation("TableGridOrigins/Containers/" + fixture,
                mode, false, false, (xml, w, _) =>
                {
                    XElement properties = xml.Descendants(w + "tblPr").Single();
                    properties.Element(w + "tblInd")!.SetAttributeValue(w + "w", leftIndent);
                    if (value is not null) properties.Element(w + "tblW")!.AddAfterSelf(new XElement(w + "jc", new XAttribute(w + "val", value)));
                }, part);

            var renderer = MathContentControlRenderer(mode);
            var control = renderer.RenderPagesAsync(Source(null, 0), null, default).ToBlockingEnumerable().Single();
            var actual = renderer.RenderPagesAsync(Source(alignment, 480), null, default).ToBlockingEnumerable().Single();
            var controlFills = DocxParagraphShadingTests.ReadRectangles(control.Content).Where(fill => fill.Color == "DBEAFE").ToArray();
            var actualFills = DocxParagraphShadingTests.ReadRectangles(actual.Content).Where(fill => fill.Color == "DBEAFE").ToArray();
            TestAssert.Equal(2, controlFills.Length);
            TestAssert.Equal(2, actualFills.Length);
            double scale = controlFills[0].Width / 180d;
            double shift = expectedLeft * scale - controlFills[0].X;
            foreach (var (before, after) in controlFills.Zip(actualFills))
            {
                Close(expectedLeft * scale, after.X);
                Close(before.Y, after.Y);
                Close(before.Width, after.Width);
                Close(before.Height, after.Height);
            }
            var beforeText = DocxCommentsTests.ReadEmbeddedGlyphTextShows(control, true).ToArray();
            var afterText = DocxCommentsTests.ReadEmbeddedGlyphTextShows(actual, true).ToArray();
            TestAssert.True(beforeText.Select(item => item.Text).SequenceEqual(afterText.Select(item => item.Text)),
                "Alignment preserves all painted prose and equations in order.");
            foreach (string label in new[] { "BOX TABLE NORTH", "BOX TABLE SOUTH" })
            {
                var before = beforeText.Single(item => item.Text.Trim() == label);
                var after = afterText.Single(item => item.Text.Trim() == label);
                Close(before.X + shift, after.X);
                Close(before.Y, after.Y);
            }
            var beforeEquationFonts = EquationFonts(control);
            var afterEquationFonts = EquationFonts(actual);
            var beforeEquation = beforeText.Where(show => beforeEquationFonts.Contains(show.Font)).ToArray();
            var afterEquation = afterText.Where(show => afterEquationFonts.Contains(show.Font)).ToArray();
            TestAssert.Equal(4, beforeEquation.Length);
            TestAssert.Equal(beforeEquation.Length, afterEquation.Length);
            foreach (var (before, after) in beforeEquation.Zip(afterEquation))
            {
                TestAssert.Equal(before.Text, after.Text);
                Close(before.X + shift, after.X);
                Close(before.Y, after.Y);
            }
            var beforeLink = control.Annotations.Single(link => link.Uri == "https://example.invalid/static-box-table");
            var afterLink = actual.Annotations.Single(link => link.Uri == beforeLink.Uri);
            Close(beforeLink.X + shift, afterLink.X);
            Close(beforeLink.Y, afterLink.Y);
            Close(beforeLink.Width, afterLink.Width);
            Close(beforeLink.Height, afterLink.Height);
            var beforeTarget = control.Annotations.Single(link => link.Destination.HasValue).Destination!.Value;
            var afterTarget = actual.Annotations.Single(link => link.Destination.HasValue).Destination!.Value;
            TestAssert.Equal(beforeTarget.PageIndex, afterTarget.PageIndex);
            Close(beforeTarget.Left!.Value + shift, afterTarget.Left!.Value);
            Close(beforeTarget.Top!.Value, afterTarget.Top!.Value);

            void Close(double expected, double observed) => TestAssert.True(Math.Abs(expected - observed) < .004d,
                $"{fixture}/{mode} expected {expected}pt, observed {observed}pt.");
        }

        static HashSet<PdfEmbeddedFont> EquationFonts(PdfPage page) =>
            page.Fonts.Where(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal))
                .Select(font => font.Font).ToHashSet();
    }

    public static void DocxContainerTableGridsResolveAlignmentFromTableStyles()
    {
        const string fixture = "TableGridOrigins/Containers/body-zero";
        DocxTable Read(string? direct, bool mixedRows = false, bool rtl = false) => ReadMutation(fixture,
            OoxPdfDocxMarkupMode.Final, false, false, (xml, w, _) =>
            {
                XElement properties = xml.Descendants(w + "tblPr").Single();
                properties.AddFirst(new XElement(w + "tblStyle", new XAttribute(w + "val", "DerivedAlignment")));
                if (direct is not null) properties.Element(w + "tblW")!.AddAfterSelf(new XElement(w + "jc", new XAttribute(w + "val", direct)));
                if (mixedRows)
                {
                    XElement row = xml.Descendants(w + "tr").First();
                    row.Element(w + "tc")!.AddBeforeSelf(new XElement(w + "trPr", new XElement(w + "jc", new XAttribute(w + "val", "left"))));
                }
            }, packageChange: zip =>
            {
                var entry = zip.GetEntry("word/styles.xml")!;
                XDocument xml;
                using (var input = entry.Open()) xml = XDocument.Load(input);
                XElement root = xml.Root!;
                var w = root.Name.Namespace;
                root.Add(new XElement(w + "style", new XAttribute(w + "type", "table"), new XAttribute(w + "styleId", "BaseAlignment"),
                    new XElement(w + "tblPr", rtl ? new XElement(w + "bidiVisual") : null,
                        new XElement(w + "jc", new XAttribute(w + "val", "center")))),
                    new XElement(w + "style", new XAttribute(w + "type", "table"), new XAttribute(w + "styleId", "DerivedAlignment"),
                        new XElement(w + "basedOn", new XAttribute(w + "val", "BaseAlignment"))));
                entry.Delete();
                using var output = zip.CreateEntry("word/styles.xml").Open();
                xml.Save(output);
            }).Tables.Single();

        TestAssert.Equal(DocxTextAlignment.Center, Read(null).Alignment);
        TestAssert.Equal(DocxTextAlignment.Right, Read("right").Alignment);
        TestAssert.Equal(DocxTextAlignment.Left, Read("left").Alignment);
        TestAssert.Equal(DocxTextAlignment.Left, Read(null, mixedRows: true).Alignment);
        TestAssert.Equal(DocxTextAlignment.Left, Read(null, rtl: true).Alignment);
    }

    public static void DocxDefaultRightToLeftAutoFitPreservesSourceCellsClipsAndLinks()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var leftSource = Read(mode, rightToLeft: false);
            var rightSource = Read(mode, rightToLeft: true);
            var left = renderer.InspectLayout(leftSource).Pages.Single().TableRows;
            var right = renderer.InspectLayout(rightSource).Pages.Single().TableRows;
            TestAssert.Equal(2, right.Count);
            var (first, second) = (right[0].Cells[0], right[0].Cells[1]);
            Close(left[0].Cells[0].Width, first.Width);
            Close(left[0].Cells[1].Width, second.Width);
            Close(first.X, second.X + second.Width);
            Close(second.X, right[1].Cells.Single().X);
            Close(first.Width + second.Width, right[1].Cells.Single().Width);
            TestAssert.True(first.X > second.X && second.X > left[0].Cells[0].X,
                "The default AutoFit grid moves to the right while keeping logical cell indexing.");

            var page = renderer.RenderPagesAsync(rightSource, null, default).ToBlockingEnumerable().Single();
            var labels = PortableRenderingTests.ReadPaintedSourceLabels(page, ["One", "Two", "Span"]);
            Close(first.X - second.X, labels[0][0].Origin.X - labels[1][0].Origin.X);
            Close(labels[1][0].Origin.X, labels[2][0].Origin.X);
            var clip = DocxNoteClippingTests.ReadPhysicalPaintFrames(page).First(frame =>
                DocxCommentsTests.ReadEmbeddedGlyphTextShows(new PdfPage(page.Width, page.Height, frame.Block, page.Fonts))
                    .Any(show => show.Text.Trim() == "One")).Clip;
            var link = page.Annotations.Single(annotation => annotation.Uri == "https://example.invalid/static-box-table");
            TestAssert.True(link.X >= clip.X - .004d && link.X + link.Width <= clip.X + clip.Width + .004d,
                "The source cell's hyperlink stays in the right-hand cell's clip.");

            if (mode == OoxPdfDocxMarkupMode.Final)
            {
                var verticalStrokes = DocxParagraphShadingTests.ReadRectangles(page.Content)
                    .Where(rect => rect.Color == "112233" && rect.Width < 1d && rect.Height > 5d)
                    .Select(rect => rect.X + rect.Width / 2d).ToArray();
                foreach (double boundary in new[] { second.X, first.X, first.X + first.Width })
                    TestAssert.True(verticalStrokes.Any(x => Math.Abs(x - boundary) < .004d),
                        "The two exterior strokes and shared seam use the physical cell edges.");

                foreach (var (alignment, asymmetric) in new[] { ("center", false), (null, true) })
                {
                    var fallback = renderer.InspectLayout(Read(mode, rightToLeft: true, alignment, asymmetric))
                        .Pages.Single().TableRows[0].Cells;
                    TestAssert.True(fallback[0].X < fallback[1].X,
                        "Authored alignment or asymmetric borders retain the prior fallback.");
                }
            }
        }

        static DocxDocument Read(OoxPdfDocxMarkupMode mode, bool rightToLeft, string? alignment = null, bool asymmetric = false) =>
            ReadMutation("TableGridOrigins/Containers/body-zero", mode, false, false, (xml, w, _) =>
            {
                XElement table = xml.Descendants(w + "tbl").Single();
                XAttribute linkId = new(table.Descendants(w + "hyperlink").Single().Attributes().Single());
                table.ReplaceNodes(
                    new XElement(w + "tblPr", rightToLeft ? new XElement(w + "bidiVisual") : null,
                        new XElement(w + "tblW", new XAttribute(w + "type", "auto"), new XAttribute(w + "w", "0")),
                        alignment is null ? null : new XElement(w + "jc", new XAttribute(w + "val", alignment)),
                        new XElement(w + "tblBorders", new[] { "top", "bottom", "left", "right", "insideH", "insideV" }
                            .Select(edge => new XElement(w + edge, new XAttribute(w + "val", "single"), new XAttribute(w + "sz", "4"),
                                new XAttribute(w + "color", asymmetric && edge == "right" ? "445566" : "112233"))))),
                    new XElement(w + "tblGrid", new[] { 800, 1000 }.Select(width => new XElement(w + "gridCol", new XAttribute(w + "w", width)))),
                    new XElement(w + "tr", Cell("One", 1100, linked: true), Cell("Two", 2500)),
                    new XElement(w + "tr", Cell("Span", 3600, span: 2)));

                XElement Cell(string label, int width, bool linked = false, int span = 1)
                {
                    var run = new XElement(w + "r", new XElement(w + "t", label));
                    return new XElement(w + "tc", new XElement(w + "tcPr",
                        new XElement(w + "tcW", new XAttribute(w + "type", "dxa"), new XAttribute(w + "w", width)),
                        span == 1 ? null : new XElement(w + "gridSpan", new XAttribute(w + "val", span))),
                        new XElement(w + "p", linked ? new XElement(w + "hyperlink", linkId, run) : run));
                }
            });

        static void Close(double expected, double observed) => TestAssert.True(Math.Abs(expected - observed) < .004d,
            $"Expected {expected}pt, observed {observed}pt.");
    }
}
