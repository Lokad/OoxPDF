using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxColumnAdmissionTests
{
    public static void DocxColumnAdmissionKeepsCompleteRowsAcrossUnequalWidths()
    {
        const string tail = "FigureTailWitness.";
        const string uri = "https://example.invalid/composed-picture/document/1";
        string[] labels = Enumerable.Range(0, 30).Select(i => $"Asset{i:000}").ToArray();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var fonts = new PortableRenderingTests.PinnedResolver(mathFont: true);
            (int Page, PdfLinkAnnotation Link, string Text) Render(int[] widths, int labelCount = 30,
                int introductionHeight = 122, int paperHeight = 220, bool forcePage = false)
            {
                var input = ReadColumnRow(mode, widths, string.Join(" ", labels.Take(labelCount)) + " " + tail,
                    introductionHeight, paperHeight, keepRow: true, skipFirstColumn: widths[0] == 90, forcePage: forcePage);
                var pages = new DocxRenderer(fonts, mode, geometry)
                    .RenderPagesAsync(input, null, default).ToBlockingEnumerable().ToArray();
                var (page, index) = pages.Select((page, index) => (page, index)).Single(x => x.page.Images.Count != 0);
                var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true).ToArray();
                string text = string.Concat(shows.Select(s => s.Text));
                TestAssert.True(Regex.Matches(text, @"Asset\d{3}").Select(m => m.Value).SequenceEqual(labels.Take(labelCount)),
                    "The complete row retains each caption label once on the same page as its picture.");
                TestAssert.True(Regex.Replace(text, @"\s+", "").Contains(tail, StringComparison.Ordinal),
                    "The caption's tail survives its frame.");
                TestAssert.True(shows.Where(s => s.Text.Contains("Asset", StringComparison.Ordinal) ||
                    s.Text.Contains("FigureTail", StringComparison.Ordinal)).All(s => s.Y >= 36d && s.Y <= paperHeight - 36d),
                    "The complete caption paints inside the admitted page.");
                var link = page.Annotations.Single(annotation => annotation.Uri == uri);
                TestAssert.True(link.Width == 36d && link.Height == 18d, "The original picture and its click keep their full extent.");
                return (index + 1, link, Regex.Replace(text, @"\s+", ""));
            }

            var control = Render([432, 90], forcePage: true);
            var automatic = Render([432, 90]);
            TestAssert.Equal(2, automatic.Page);
            TestAssert.Equal(control, automatic);

            var narrow = Render([432, 90], labelCount: 2);
            TestAssert.Equal(1, narrow.Page);
            TestAssert.True(narrow.Link.X is >= 486d and < 487d, "A shorter caption still takes the narrower next column.");

            var reversed = Render([90, 432]);
            TestAssert.Equal(2, reversed.Page);
            TestAssert.True(reversed.Link.X is >= 144d and < 145d, "A narrower first column on the next page cannot own the row.");

            var later = Render([206, 90, 208], introductionHeight: 194, paperHeight: 278);
            TestAssert.Equal(1, later.Page);
            TestAssert.True(later.Link.X is >= 368d and < 369d, "The next fitting wider column can still own the row on the same page.");
        }
    }

    public static void DocxColumnAdmissionSplitRowsReuseTheirMeasuredGrid()
    {
        const string tail = "FigureTailWitness.";
        const string uri = "https://example.invalid/composed-picture/document/1";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (var (widths, captionCount, fixedWidth) in new (int[], int, int?)[]
        {
            ([432, 90], 150, null), ([90, 432], 150, null), ([261, 261], 150, null), ([432, 90], 35, 90)
        })
        {
            string[] labels = Enumerable.Range(0, captionCount).Select(i => $"Asset{i:000}").ToArray();
            var input = ReadColumnRow(mode, widths, string.Join(" ", labels) + " " + tail, introductionHeight: 25,
                paperHeight: 220, keepRow: false, fixedWidth: fixedWidth);
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode, geometry);
            var pages = renderer.RenderPagesAsync(input, null, default).ToBlockingEnumerable().ToArray();
            var shows = pages.SelectMany(page => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)).ToArray();
            string text = string.Concat(shows.Select(s => s.Text));
            TestAssert.True(Regex.Matches(text, @"Asset\d{3}").Select(m => m.Value).SequenceEqual(labels),
                "A row fragment must replay its measured grid and paint each authored label once and in order.");
            TestAssert.Contains(tail, Regex.Replace(text, @"\s+", ""));
            TestAssert.True(shows.Where(s => s.Text.Contains("Asset", StringComparison.Ordinal) ||
                    s.Text.Contains("FigureTail", StringComparison.Ordinal)).All(s => s.Y is >= 36d and <= 184d),
                "Caption ink stays inside its admitted vertical frame.");
            var imagePage = pages.Single(page => page.Images.Count != 0);
            TestAssert.Equal(1, imagePage.Images.Count);
            var link = pages.SelectMany(page => page.Annotations).Single(annotation => annotation.Uri == uri);
            TestAssert.True(imagePage.Annotations.Contains(link) && link.Width == 36d && link.Height == 18d,
                "The full linked picture belongs to one fragment.");
            bool paintsSecondColumn = shows.Any(s => s.Text.Contains("Asset", StringComparison.Ordinal) &&
                s.X >= 36d + widths[0] + 18d);
            TestAssert.Equal(widths[0] == widths[1] || fixedWidth is not null, paintsSecondColumn);
        }
    }

    public static void DocxColumnAdmissionSplitRowsHonorSelectedStaticCapacity()
    {
        const string tail = "FigureTailWitness.";
        string[] labels = Enumerable.Range(0, 150).Select(i => $"Asset{i:000}").ToArray();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var input = ReadColumnRow(mode, [540], string.Join(" ", labels) + " " + tail,
                introductionHeight: 25, paperHeight: 220, keepRow: false);
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode, geometry);
            var final = TestAssert.NotNull(input.FinalSectionBreak);
            int noFooterSecondPageLabels = 0;
            foreach (int footerLines in new[] { 0, 5 })
            {
                var footer = Enumerable.Range(1, footerLines).Select(index => DocxBodyElementFactory.CreateParagraph(
                    DocxTests.CreateDocxLayoutParagraph($"EvenFooterWitness{index}.", 12d, 24d) with
                    {
                        Spacing = DocxParagraphSpacing.Empty with { LineRuleValue = "exact", LineValue = "480" }
                    })).Cast<DocxBodyElement>().ToArray();
                var settings = final.PageSettings with
                {
                    EvenAndOddHeaders = true,
                    FooterDistancePoints = 8d,
                    FooterBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>> { ["even"] = footer }
                };
                var pages = renderer.RenderPagesAsync(input with
                {
                    PageSettings = settings,
                    FinalSectionBreak = final with { PageSettings = settings }
                }, null, default).ToBlockingEnumerable().ToArray();
                var shows = pages.Select(page => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
                    usePageCoordinates: true).ToArray()).ToArray();
                string text = string.Concat(shows.SelectMany(page => page).Select(show => show.Text));
                TestAssert.True(Regex.Matches(text, @"Asset\d{3}").Select(match => match.Value).SequenceEqual(labels),
                    "The live footer capacity preserves every source label in order.");
                TestAssert.Contains(tail, Regex.Replace(text, @"\s+", ""));
                var imagePage = pages.Single(page => page.Images.Count != 0);
                TestAssert.Equal(1, imagePage.Images.Count);
                var link = imagePage.Annotations.Single(annotation =>
                    annotation.Uri == "https://example.invalid/composed-picture/document/1");
                TestAssert.Equal(36d, link.Width);
                TestAssert.Equal(18d, link.Height);
                int secondPageLabels = shows[1].Sum(show => Regex.Matches(show.Text, @"Asset\d{3}").Count);
                if (footerLines == 0)
                {
                    noFooterSecondPageLabels = secondPageLabels;
                    continue;
                }

                TestAssert.True(secondPageLabels > 0 && secondPageLabels < noFooterSecondPageLabels,
                    "The continuation uses the available even-page space and carries the rest forward.");
                for (int pageIndex = 0; pageIndex < pages.Length; pageIndex++)
                {
                    var painted = shows[pageIndex];
                    var footerShows = painted.Where(show => show.Text.Contains("EvenFooterWitness", StringComparison.Ordinal)).ToArray();
                    TestAssert.Equal(pageIndex % 2 == 0 ? 0 : footerLines, footerShows.Length);
                    if (footerShows.Length == 0) continue;
                    double footerInkTop = footerShows.Max(show => show.Y + show.Size);
                    TestAssert.True(painted.Where(show => show.Text.Contains("Asset", StringComparison.Ordinal) ||
                            show.Text.Contains("FigureTail", StringComparison.Ordinal))
                        .All(show => show.Y - show.Size * .25d >= footerInkTop),
                        "A continuation's complete caption stays vertically clear of its selected footer.");
                }
            }
        }
    }

    private static DocxDocument ReadColumnRow(OoxPdfDocxMarkupMode mode, int[] widths, string captionText,
        int introductionHeight, int paperHeight, bool keepRow, bool skipFirstColumn = false, bool forcePage = false,
        int? fixedWidth = null) =>
        DocxInlineCompositionTests.ReadMutation("Composition/composed-picture-navigation-report", mode, false, false, (source, w, _) =>
        {
            XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
            var body = source.Root!.Element(w + "body")!;
            var picture = body.Descendants(w + "r").First(run => (string?)run.Element(w + "drawing")?
                .Element(wp + "inline")?.Element(wp + "docPr")?.Attribute("id") == "1");
            var settings = body.Element(w + "sectPr")!;
            settings.Elements().Where(e => e.Name != w + "pgSz" && e.Name != w + "pgMar").Remove();
            settings.Element(w + "pgSz")!.SetAttributeValue(w + "w", "12240");
            settings.Element(w + "pgSz")!.SetAttributeValue(w + "h", paperHeight * 20);
            foreach (string side in new[] { "top", "bottom", "left", "right" })
                settings.Element(w + "pgMar")!.SetAttributeValue(w + side, "720");
            settings.Add(new XElement(w + "cols", new XAttribute(w + "num", widths.Length),
                new XAttribute(w + "equalWidth", "0"), new XAttribute(w + "space", "360"),
                widths.Select((width, index) => new XElement(w + "col", new XAttribute(w + "w", 20 * width),
                    index + 1 == widths.Length ? null : new XAttribute(w + "space", "360")))));

            XElement Paragraph(string text, XElement? properties) => new(w + "p",
                properties is null ? null : new XElement(w + "pPr", properties), new XElement(w + "r", new XElement(w + "t", text)));
            XElement Break(string type) =>
                new(w + "p", new XElement(w + "r", new XElement(w + "br", new XAttribute(w + "type", type))));
            XElement Width(string name) => new(w + name, new XAttribute(w + "w", fixedWidth is { } points ? points * 20 : 5000),
                new XAttribute(w + "type", fixedWidth is null ? "pct" : "dxa"));
            var introduction = Paragraph("Manufacturing registry introduction.",
                new XElement(w + "spacing", new XAttribute(w + "line", 20 * introductionHeight),
                    new XAttribute(w + "lineRule", "exact")));
            var caption = Paragraph(captionText, keepRow ? new XElement(w + "keepLines") : null);
            var table = new XElement(w + "tbl",
                new XElement(w + "tblPr", Width("tblW"), new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed"))),
                new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", "8640"))),
                new XElement(w + "tr", keepRow ? new XElement(w + "trPr", new XElement(w + "cantSplit")) : null,
                    new XElement(w + "tc", new XElement(w + "tcPr", Width("tcW")),
                        new XElement(w + "p", new XElement(picture)), caption)));
            body.ReplaceNodes(skipFirstColumn ? Break("column") : null, introduction,
                forcePage ? Break("page") : null, table, settings);
        });
}
