using System.Xml.Linq;
using Lokad.OoxPdf.Docx;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxOriginalProseDeletionKeepsSectionNoteNumbering()
    {
        const string fixture = "CompositionProbes/math-custom-note-footnote-1";
        const OoxPdfDocxMarkupMode original = OoxPdfDocxMarkupMode.Original;
        var control = ReadMutation(fixture, original, false, false);
        var revised = ReadWithDeletion(original, "prose");
        TestAssert.True(AutomaticLabels(revised).SequenceEqual(["iv", "09", "10"]),
            "Selected literal prose preserves the authored section starts and formats.");

        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), original,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var expected = renderer.RenderPagesAsync(control, null, default).ToBlockingEnumerable().ToArray();
        var actual = renderer.RenderPagesAsync(revised, null, default).ToBlockingEnumerable().ToArray();
        AssertCustomMarkPaint(expected, actual, count: 1);
        var storedDeletion = ReadWithDeletion(original, "prose", wrapInline: true);
        TestAssert.True(AutomaticLabels(storedDeletion).SequenceEqual(["iv", "09", "10"]),
            "Stored inline content retains the paragraph's selected note counters.");
        var wrapped = renderer.RenderPagesAsync(storedDeletion, null, default).ToBlockingEnumerable().ToArray();
        AssertCustomMarkPaint(expected, wrapped, count: 1);

        TestAssert.True(AutomaticLabels(ReadWithDeletion(original, "custom")).SequenceEqual(["iv", "09", "10"]),
            "An explicit custom reference does not consume an automatic counter in the selected Original source.");
        TestAssert.True(AutomaticLabels(ReadWithDeletion(original, "custom", wrapParagraph: true))
            .SequenceEqual(["iv", "09", "10"]), "A rich-text block retains its selected paragraph as the same section owner.");
        TestAssert.True(AutomaticLabels(ReadWithDeletion(original, "automatic")).SequenceEqual(["105", "106", "107", "108"]),
            "A deleted automatic reference retains the section-numbering fallback.");
        TestAssert.True(AutomaticLabels(ReadWithDeletion(original, "mixed")).SequenceEqual(["105", "106", "107"]),
            "Mixed run payload retains the existing fallback even when the run also contains a custom mark.");
        TestAssert.True(AutomaticLabels(ReadWithDeletion(OoxPdfDocxMarkupMode.AllMarkup, "prose"))
            .SequenceEqual(["105", "106", "107"]), "Visible revision markup retains its existing section-numbering fallback.");

        DocxDocument ReadWithDeletion(OoxPdfDocxMarkupMode mode, string kind, bool wrapParagraph = false, bool wrapInline = false) =>
            ReadMutation(fixture, mode, false, false, (xml, w, _) =>
            {
                string text = kind == "prose" ? "Delta public body before note " : "*";
                XElement literal = xml.Descendants(w + "t").Single(node => node.Value == text);
                XElement run = literal.Parent!;
                if (kind == "automatic")
                    run.Element(w + "footnoteReference")!.SetAttributeValue(w + "customMarkFollows", "0");
                if (kind == "mixed")
                    literal.AddAfterSelf(new XElement(w + "tab"));
                literal.Name = w + "delText";
                var deletion = new XElement(w + "del", new XAttribute(w + "id", "904"),
                    new XAttribute(w + "author", "Public Probe"), new XAttribute(w + "date", "2024-01-02T03:04:05Z"));
                run.AddBeforeSelf(deletion);
                run.Remove();
                deletion.Add(run);
                if (wrapInline || wrapParagraph)
                {
                    var owner = wrapInline ? deletion : deletion.Parent!;
                    var content = new XElement(w + "sdtContent");
                    owner.ReplaceWith(new XElement(w + "sdt",
                        new XElement(w + "sdtPr", new XElement(w + "id", new XAttribute(w + "val", "445")),
                            new XElement(w + "richText")), content));
                    content.Add(owner);
                }
            });

        static IEnumerable<string> AutomaticLabels(DocxDocument source) =>
            DocxBlockTraversal.EnumerateBodyParagraphs(source)
                .SelectMany(paragraph => paragraph.InlineReferences)
                .Where(reference => reference.Kind == DocxRelatedStoryKind.Footnote && reference.DisplayText is not null)
                .Select(reference => reference.DisplayText!);
    }
}
