using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxStaticFooterContextualSpacingPreservesPictureAndBodyPageOwnership()
    {
        const string fixture = "CompositionProbes/composed-static-picture-report";
        const string caption = "Public synthetic composition portfolio";
        const string distinctStyle = "PublicCaption";
        XNamespace word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (var (mode, geometry) in new[]
        {
            (OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout),
            (OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
        })
        {
            PdfPage[] zero = Render(0, contextual: true);
            PdfPage[] sameStyle = Render(960, contextual: true);
            PdfPage[] disabled = Render(960, contextual: false);
            PdfPage[] differentStyle = Render(960, contextual: true, differentStyle: true);
            var zeroOwners = BodySectionOwners(zero);
            var sameStyleOwners = BodySectionOwners(sameStyle);
            var disabledOwners = BodySectionOwners(disabled);
            var differentStyleOwners = BodySectionOwners(differentStyle);
            foreach (var owners in new[] { zeroOwners, sameStyleOwners, disabledOwners, differentStyleOwners })
                TestAssert.True(owners.Select(owner => owner.Section).SequenceEqual(Enumerable.Range(1, 12)),
                    "Every body section must paint once in source order.");

            TestAssert.True(zeroOwners.SequenceEqual(sameStyleOwners),
                "The suppressed gap keeps each body section on its zero-gap control page.");
            TestAssert.True(disabledOwners.SequenceEqual(differentStyleOwners),
                "A different style preserves the ordinary after-gap and page ownership.");
            if (mode == OoxPdfDocxMarkupMode.Final)
                TestAssert.True(!zeroOwners.SequenceEqual(disabledOwners), "The ordinary 48pt gap moves a body section.");

            TestAssert.Equal(zero.Length, sameStyle.Length);
            TestAssert.Equal(disabled.Length, differentStyle.Length);
            TestAssert.True(zero.Select(FooterPicture).SequenceEqual(sameStyle.Select(FooterPicture)),
                "The picture keeps its zero-gap position when contextual spacing applies.");
            TestAssert.True(disabled.Select(FooterPicture).SequenceEqual(differentStyle.Select(FooterPicture)),
                "The picture retains the ordinary gap with a different paragraph style.");
            TestAssert.True(FooterPicture(disabled[0]).Y - FooterPicture(zero[0]).Y > 0d,
                "Retaining the ordinary gap pushes the picture upward while the footer stays anchored.");

            PdfPage[] Render(int after, bool contextual, bool differentStyle = false)
            {
                var document = ReadMutation(fixture, mode, false, false, (xml, w, _) =>
                {
                    var paragraphs = xml.Root!.Elements(w + "p").ToArray();
                    var properties = paragraphs[0].Element(w + "pPr")!;
                    var spacing = properties.Element(w + "spacing")!;
                    spacing.SetAttributeValue(w + "after", after);
                    spacing.AddAfterSelf(new XElement(w + "contextualSpacing", new XAttribute(w + "val", contextual ? 1 : 0)));
                    if (differentStyle)
                        paragraphs[1].AddFirst(new XElement(w + "pPr", new XElement(w + "pStyle", new XAttribute(w + "val", distinctStyle))));
                }, partOverride: "word/footer1.xml", packageChange: differentStyle ? archive =>
                {
                    var entry = archive.GetEntry("word/styles.xml")!;
                    XDocument styles;
                    using (var stream = entry.Open()) styles = XDocument.Load(stream);
                    styles.Root!.Add(new XElement(word + "style", new XAttribute(word + "type", "paragraph"),
                        new XAttribute(word + "styleId", distinctStyle), new XElement(word + "name", new XAttribute(word + "val", "Public caption"))));
                    entry.Delete();
                    using var output = archive.CreateEntry("word/styles.xml").Open();
                    styles.Save(output);
                } : null);
                return new DocxRenderer(resolver, mode, geometry).RenderPagesAsync(document, null, default)
                    .ToBlockingEnumerable().ToArray();
            }
        }

        static (int Section, int Page)[] BodySectionOwners(PdfPage[] pages) => pages
            .SelectMany((page, index) => Regex.Matches(DocxPageFootnoteNumberingTests.DecodeText(page), @"Review section (\d+)\.")
                .Select(match => (int.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture), index + 1)))
            .ToArray();

        static PdfRectangle FooterPicture(PdfPage page)
        {
            TestAssert.Contains(caption, DocxPageFootnoteNumberingTests.DecodeText(page));
            var (bounds, clip) = ReadPictureBounds(page).MinBy(picture => picture.Bounds.Y);
            TestAssert.True(bounds.Width > 0d && bounds.Height > 0d && bounds.Y < page.Height / 2d &&
                bounds.X >= clip.X - .01d && bounds.X + bounds.Width <= clip.X + clip.Width + .01d &&
                bounds.Y >= clip.Y - .01d && bounds.Y + bounds.Height <= clip.Y + clip.Height + .01d,
                "The page paints a complete footer picture inside its clip.");
            return bounds;
        }
    }
}
