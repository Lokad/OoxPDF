using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxNestedCellFitTextKeepsLaterParagraphMathPictureAndLink()
    {
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = MathContentControlRenderer(mode);
        var ordinaryDiagnostics = new List<OoxPdfDiagnostic>();
        var fittedDiagnostics = new List<OoxPdfDiagnostic>();
        var bookmarkedDiagnostics = new List<OoxPdfDiagnostic>();
        var direct = Render(Read(fit: false), ordinaryDiagnostics);
        var fitted = Render(Read(fit: true), fittedDiagnostics);
        var bookmarked = Render(Read(fit: true, bookmarkLeadingParagraph: true), bookmarkedDiagnostics);
        AssertMathContentControlPages(direct, fitted);
        AssertMathContentControlPages(fitted, bookmarked);
        TestAssert.True(ordinaryDiagnostics.SequenceEqual(fittedDiagnostics), "The later paragraph retains its ordinary diagnostics.");
        TestAssert.True(fittedDiagnostics.SequenceEqual(bookmarkedDiagnostics), "A block bookmark does not change cell fitting.");

        AssertLaterNestedContent(bookmarked);

        var fittedFirst = Read(fit: true, leadingParagraph: false);
        TestAssert.True(!DocxMathParagraphPolicy.EnumeratePreparationCandidates(fittedFirst, default).Any(paragraph =>
                paragraph.Images.Count == 1 && paragraph.Equations.Count == 2 && paragraph.Hyperlinks.Count == 1),
            "The same mixed paragraph retains its existing fallback when it owns authored fitting.");
        var projected = Read(fit: true, leadingDeletion: true);
        TestAssert.True(!DocxMathParagraphPolicy.EnumeratePreparationCandidates(projected, default).Any(paragraph =>
                paragraph.Images.Count == 1 && paragraph.Equations.Count == 2 && paragraph.Hyperlinks.Count == 1),
            "An excluded source paragraph retains the existing fallback for projected ownership.");

        PdfPage[] Render(DocxDocument source, List<OoxPdfDiagnostic> messages) =>
            renderer.RenderPagesAsync(source, messages.Add, default).ToBlockingEnumerable().ToArray();

        static DocxDocument Read(bool fit, bool leadingParagraph = true, bool leadingDeletion = false, bool bookmarkLeadingParagraph = false) =>
            ReadNestedFitReport(mode, fit, (_, cell, paragraph, w) =>
            {
                if (leadingParagraph)
                {
                    var first = new XElement(w + "p");
                    paragraph.AddBeforeSelf(first);
                    if (bookmarkLeadingParagraph)
                    {
                        first.AddBeforeSelf(new XElement(w + "bookmarkStart", new XAttribute(w + "id", "705"), new XAttribute(w + "name", "CellFitMark")));
                        first.AddAfterSelf(new XElement(w + "bookmarkEnd", new XAttribute(w + "id", "705")));
                    }
                }
                if (leadingDeletion) cell.Element(w + "tcPr")!.AddAfterSelf(new XElement(w + "del",
                    new XAttribute(w + "id", "72"), new XAttribute(w + "author", "Public author"), new XElement(w + "p")));
            });
    }

    public static void DocxNestedCellFitTextKeepsLaterParagraphsAcrossCommentRanges()
    {
        const string reviewText = "Check the calculation alongside the illustration.";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var inline = Render(blockRange: false);
            var block = Render(blockRange: true);
            AssertLaterNestedContent(inline);
            AssertLaterNestedContent(block);
            if (mode == OoxPdfDocxMarkupMode.Final)
                AssertMathContentControlPages(inline, block);
            else
            {
                TestAssert.Contains(reviewText, DocxPageFootnoteNumberingTests.DecodeText(inline[0]));
                TestAssert.Contains(reviewText, DocxPageFootnoteNumberingTests.DecodeText(block[0]));
            }

            PdfPage[] Render(bool blockRange)
            {
                var source = ReadNestedFitReport(mode, fit: true, (xml, cell, paragraph, w) =>
                {
                    var start = xml.Descendants(w + "commentRangeStart").Single();
                    var end = xml.Descendants(w + "commentRangeEnd").Single();
                    var reference = xml.Descendants(w + "commentReference").Single();
                    start.Remove();
                    end.Remove();
                    reference.Remove();
                    var run = new XElement(w + "r", new XElement(w + "t", "Fitted cell opening."));
                    var first = new XElement(w + "p", run);
                    paragraph.AddBeforeSelf(first);
                    XElement rangeOwner = blockRange ? first : run;
                    rangeOwner.AddBeforeSelf(start);
                    rangeOwner.AddAfterSelf(end);
                    cell.Add(new XElement(w + "p", new XElement(w + "r", reference)));
                });
                return renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            }
        }
    }

    private static DocxDocument ReadNestedFitReport(OoxPdfDocxMarkupMode mode, bool fit,
        Action<XDocument, XElement, XElement, XNamespace> edit) =>
        ReadMutation("Composition/composed-nested-navigation-report", mode, false, false, (xml, w, m) =>
        {
            var paragraph = xml.Descendants(w + "tc").SelectMany(cell => cell.Elements(w + "p")).Single(p =>
                p.Descendants(m + "oMath").Count() == 2 && p.Descendants(w + "drawing").Count() == 1 &&
                p.Descendants(w + "hyperlink").Count() == 1);
            var cell = paragraph.Parent!;
            TestAssert.Equal(2, paragraph.Ancestors(w + "tbl").Count());
            TestAssert.Equal(1, cell.Elements(w + "p").Count());
            if (fit) cell.Element(w + "tcPr")!.Add(new XElement(w + "tcFitText"));
            edit(xml, cell, paragraph, w);
        });

    private static void AssertLaterNestedContent(PdfPage[] pages)
    {
        string math = string.Concat(pages.SelectMany(page => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
                usePageCoordinates: true, honorActualText: false,
                fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal)))
            .Select(show => show.Text)).Normalize(NormalizationForm.FormKC);
        TestAssert.Equal(2, math.Split("ratetime", StringSplitOptions.None).Length - 1);
        TestAssert.Equal(2, pages.Sum(page => page.Images.Sum(image =>
            Regex.Matches(page.Content, "/" + Regex.Escape(image.ResourceName) + @"\s+Do\b").Count)));
        TestAssert.Equal(1, pages[0].Annotations.Count(link => link.Destination?.PageIndex == 0));
    }
}
