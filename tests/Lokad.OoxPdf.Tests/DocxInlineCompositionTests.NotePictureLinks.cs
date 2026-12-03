using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxPictureOnlyFootnoteKeepsItsBodyReferenceDestination()
    {
        const string fixture = "CompositionProbes/linked-footnote-picture-report";
        const string pictureUri = "https://example.invalid/footnote-picture/footnotes/501";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            PdfPage[] control = Render(withText: true);
            PdfPage[] pictureOnly = Render(withText: false);
            var controlPicture = FindPicture(control);
            var editedPicture = FindPicture(pictureOnly);
            var (referencePage, controlLink) = control.SelectMany((page, index) =>
                page.Annotations.Where(link => link.Destination is { Top: double top } destination &&
                    destination.PageIndex == controlPicture.Page &&
                    Math.Abs(top - controlPicture.Link.Y - controlPicture.Link.Height) < 2d)
                    .Select(link => (index, link))).Single();
            var restoredLink = pictureOnly[referencePage].Annotations.Single(link => link.Destination is not null &&
                link.X == controlLink.X && link.Y == controlLink.Y &&
                link.Width == controlLink.Width && link.Height == controlLink.Height);
            TestAssert.Equal(editedPicture.Page, restoredLink.Destination!.Value.PageIndex);
            TestAssert.True(Math.Abs(restoredLink.Destination.Value.Top!.Value - editedPicture.Link.Y - editedPicture.Link.Height) < 2d,
                "The reference opens the placed note at the top of its picture.");
            TestAssert.Equal(controlPicture.Link.Width, editedPicture.Link.Width);
            TestAssert.Equal(controlPicture.Link.Height, editedPicture.Link.Height);

            PdfPage[] Render(bool withText)
            {
                var source = ReadMutation(fixture, mode, false, false, (xml, w, _) =>
                {
                    var note = xml.Descendants(w + "footnote").Single(n => (string?)n.Attribute(w + "id") == "2");
                    var paragraph = note.Elements(w + "p").First();
                    var picture = paragraph.Elements(w + "r").Single(run => run.Element(w + "drawing") is not null);
                    var text = paragraph.Elements(w + "r").First();
                    note.Elements().Skip(1).Remove();
                    paragraph.Elements().Where(child => child != picture && child.Name != w + "pPr" &&
                        (!withText || child != text)).Remove();
                }, "word/footnotes.xml");
                return renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            }
        }

        static (int Page, PdfLinkAnnotation Link) FindPicture(IReadOnlyList<PdfPage> pages) =>
            pages.SelectMany((page, index) => page.Annotations.Where(link => link.Uri == pictureUri)
                .Select(link => (index, link))).Single();
    }

    public static void DocxNotePictureLinksKeepClippedMissingAndActionFallbacks()
    {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        foreach (string variant in new[] { "clipped", "missing", "action" })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var source = ReadMutation("Composition/composed-picture-navigation-report", mode, false, false,
                (xml, w, _) =>
                {
                    if (variant == "missing") xml.Descendants(a + "blip").Single().SetAttributeValue(r + "embed", "missing");
                    if (variant == "action") xml.Descendants(a + "hlinkClick").Single().SetAttributeValue("action", "unsupported");
                    if (variant == "clipped")
                    {
                        var paragraph = xml.Descendants(w + "p").Single(p => p.Descendants(a + "blip").Any());
                        var properties = paragraph.Element(w + "pPr");
                        if (properties is null) { properties = new XElement(w + "pPr"); paragraph.AddFirst(properties); }
                        var spacing = properties.Element(w + "spacing");
                        if (spacing is null) { spacing = new XElement(w + "spacing"); properties.Add(spacing); }
                        spacing.SetAttributeValue(w + "line", "20");
                        spacing.SetAttributeValue(w + "lineRule", "exact");
                    }
                }, "word/endnotes.xml");
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var diagnostics = new List<OoxPdfDiagnostic>();
            var pages = renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
            var links = pages.SelectMany(page => page.Annotations).Where(link =>
                link.Uri?.StartsWith("https://example.invalid/composed-picture/", StringComparison.Ordinal) == true).ToArray();
            TestAssert.Equal(0, links.Count(link => link.Uri!.Contains("/endnotes/", StringComparison.Ordinal)));
            TestAssert.Equal(2 + 2 * pages.Length, links.Length);
            TestAssert.Equal(2 + 2 * pages.Length + (variant == "missing" ? 0 : 1), pages.Sum(page => page.Images.Count));
            TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Picture navigation fallbacks preserve neighboring supported equations.");
            using var cancellation = new CancellationTokenSource(); cancellation.Cancel();
            TestAssert.Throws<OperationCanceledException>(() => renderer.RenderPagesAsync(source, null, cancellation.Token).ToBlockingEnumerable().ToArray());
        }
    }
}
