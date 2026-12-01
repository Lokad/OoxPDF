using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxEndnoteBlockTests
{
    public static void DocxMeasuredEndnoteRowsRetainVisibleTextInsertions()
    {
        string[] labels = Enumerable.Range(0, 160).Select(i => $"FlowToken{i:000}").ToArray();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
            (int RowPage, string RowText, PdfLinkAnnotation[] Links) ReadPaint(
                bool insertPrefix = false, bool insertCaption = false, bool splitSpace = false, bool tall = false,
                bool mixedProperties = false)
            {
                var source = DocxInlineCompositionTests.ReadMutation("CompositionProbes/mixed-note-endnote-table",
                    mode, false, false, (xml, w, _) =>
                    {
                        var note = xml.Root!.Elements(w + "endnote").Single(n => (string?)n.Attribute(w + "id") == "37");
                        var row = note.Element(w + "tbl")!.Element(w + "tr")!;
                        row.AddFirst(new XElement(w + "trPr", new XElement(w + "trHeight",
                            new XAttribute(w + "val", "8400"), new XAttribute(w + "hRule", "atLeast"))));
                        var caption = row.Descendants(w + "p").Single();
                        caption.Add(new XElement(w + "r", new XElement(w + "t",
                            " " + string.Join(" ", labels) + " TrailBoundarySentinel.")));
                        if (!insertPrefix && !insertCaption) return;
                        var paragraph = insertPrefix ? note.Element(w + "p")! : caption;
                        var run = paragraph.Elements(w + "r").First(r =>
                            r.Element(w + "t") is { } t && t.Value.Any(c => !char.IsWhiteSpace(c)) && !t.Value.Contains('*'));
                        var insertion = new XElement(w + "ins", new XAttribute(w + "id", "6804"),
                            new XAttribute(w + "author", "Public Reviewer"), new XElement(run));
                        run.ReplaceWith(insertion);
                        if (splitSpace)
                        {
                            var literal = insertion.Element(w + "r")!.Element(w + "t")!;
                            TestAssert.True(literal.Value.EndsWith(' '), "The source caption owns a trailing separator.");
                            literal.Value = literal.Value[..^1];
                            var separator = new XElement(run);
                            separator.Element(w + "t")!.Value = " ";
                            separator.Element(w + "t")!.SetAttributeValue(XNamespace.Xml + "space", "preserve");
                            insertion.Add(separator);
                        }
                        if (mixedProperties)
                        {
                            var properties = paragraph.Element(w + "pPr")!;
                            var previous = new XElement(properties);
                            previous.Elements(w + "spacing").Remove();
                            previous.Add(new XElement(w + "spacing", new XAttribute(w + "after", "480")));
                            properties.Add(new XElement(w + "pPrChange", new XAttribute(w + "id", "6805"),
                                new XAttribute(w + "author", "Public Reviewer"), previous));
                        }
                    }, partOverride: "word/endnotes.xml", packageChange: zip =>
                    {
                        if (tall) return;
                        var entry = zip.GetEntry("word/document.xml")!;
                        XDocument document;
                        using (var stream = entry.Open()) document = XDocument.Load(stream);
                        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                        foreach (var size in document.Descendants(w + "pgSz"))
                            size.SetAttributeValue(w + "h", "12000");
                        entry.Delete();
                        using var output = zip.CreateEntry("word/document.xml").Open();
                        document.Save(output);
                    });
                if (mixedProperties)
                {
                    var owner = source.RelatedStories.Single(item => item.Id == "37")
                        .BodyElements.OfType<DocxParagraphElement>().First().Paragraph;
                    TestAssert.True(owner.PropertyRevision is not null,
                        $"A {mode} mixed control contains the parsed paragraph property revision.");
                }
                var pages = new DocxRenderer(resolver, mode, geometry)
                    .RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
                var row = pages.Select((page, index) => (Page: page, Index: index)).Single(x => x.Page.Images.Count != 0);
                var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(row.Page, usePageCoordinates: true,
                    includeTextTransforms: true, honorActualText: false).ToArray();
                string text = string.Concat(shows.Select(show => show.Text)).Normalize(NormalizationForm.FormKC);
                TestAssert.Equal(2, Regex.Matches(text, "ratetime").Count);
                TestAssert.Equal(1, row.Page.Images.Count);
                if (!mixedProperties)
                {
                    var actual = Regex.Matches(text, @"FlowToken\d{3}").Select(m => m.Value);
                    TestAssert.True(actual.SequenceEqual(labels), "All authored row labels paint in order, exactly once.");
                    TestAssert.Contains("TrailBoundarySentinel.", text);
                    TestAssert.True(shows.Where(show =>
                        show.Text.Contains("FlowToken", StringComparison.Ordinal) ||
                        show.Text.Contains("TrailBoundarySentinel.", StringComparison.Ordinal))
                        .All(show => show.Y >= 0d && show.Y <= row.Page.Height),
                        "The row's text paints on its physical page.");
                }
                var links = pages.SelectMany(page => page.Annotations).ToArray();
                TestAssert.Equal(4, links.Length);
                TestAssert.True(links.All(link => link.Destination is { PageIndex: >= 0 } destination &&
                    destination.PageIndex < pages.Length), "The source's internal links retain valid physical destinations.");
                return (row.Index, Regex.Replace(text, @"\s+", ""), links);
            }

            var plain = ReadPaint();
            TestAssert.Equal(2, plain.RowPage);
            foreach (var inserted in new[] { ReadPaint(insertPrefix: true), ReadPaint(insertCaption: true),
                ReadPaint(insertCaption: true, splitSpace: true) })
            {
                TestAssert.True(inserted.RowPage == plain.RowPage,
                    "The complete measured row stays on the accepted control's page.");
                TestAssert.Equal(plain.RowText, inserted.RowText);
                TestAssert.True(inserted.Links.Select(l => l.Destination!.Value.PageIndex)
                    .SequenceEqual(plain.Links.Select(l => l.Destination!.Value.PageIndex)),
                    "The tracked run does not change the internal link owners.");
            }
            TestAssert.True(ReadPaint(insertPrefix: true, tall: true).RowPage == 1,
                "The complete tall control still fits with its prefix.");
            TestAssert.True(ReadPaint(insertPrefix: true, mixedProperties: true).RowPage == 1,
                "Mixed paragraph property revisions retain the existing fallback.");
        }
    }
}
