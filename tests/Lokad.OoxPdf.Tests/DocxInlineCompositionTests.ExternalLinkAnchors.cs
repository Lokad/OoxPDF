using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxExternalLinkAnchorsMatchLiteralFragmentsInComposedReport()
    {
        const string fixture = "Composition/composed-static-cell-report";
        const string target = "https://example.org/method";
        const string anchor = "AcceptanceCriteria";
        const string uri = target + "#" + anchor;
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = MathContentControlRenderer(mode);
        var literalDiagnostics = new List<OoxPdfDiagnostic>();
        var authoredDiagnostics = new List<OoxPdfDiagnostic>();
        var literal = ReadMutation(fixture, mode, false, false, (xml, _, _) =>
        {
            var relationship = xml.Descendants(OoxNamespaces.PackageRelationshipsNamespace + "Relationship")
                .Single(element => (string?)element.Attribute("Id") == "link");
            TestAssert.Equal(target, (string?)relationship.Attribute("Target"));
            relationship.SetAttributeValue("Target", uri);
        }, partOverride: "word/_rels/document.xml.rels", diagnosticSink: literalDiagnostics.Add);
        var authored = ReadMutation(fixture, mode, false, false, (xml, w, _) =>
        {
            var links = xml.Descendants(w + "hyperlink")
                .Where(element => (string?)element.Attribute(OoxNamespaces.RelationshipsNamespace + "id") == "link").ToArray();
            TestAssert.Equal(2, links.Length);
            foreach (var link in links) link.SetAttributeValue(w + "anchor", anchor);
        }, diagnosticSink: authoredDiagnostics.Add);

        var sourceLinks = DocxBlockTraversal.EnumerateBodyParagraphs(authored).SelectMany(paragraph => paragraph.Hyperlinks)
            .Where(link => link.TargetMode == "External").ToArray();
        TestAssert.Equal(2, sourceLinks.Length);
        TestAssert.True(sourceLinks.All(link => link.Anchor == anchor && link.Target == target),
            "The original anchor and relationship Target both remain available on the source links.");

        var before = renderer.RenderPagesAsync(literal, literalDiagnostics.Add, default).ToBlockingEnumerable().ToArray();
        var after = renderer.RenderPagesAsync(authored, authoredDiagnostics.Add, default).ToBlockingEnumerable().ToArray();
        AssertMathContentControlPages(before, after);
        TestAssert.True(literalDiagnostics.SequenceEqual(authoredDiagnostics), "The two encodings keep the report's diagnostics.");

        var annotations = after.SelectMany(page => page.Annotations).ToArray();
        TestAssert.Equal(2, annotations.Count(link => link.Uri == uri));
        TestAssert.True(annotations.All(link => link.Uri != target) && annotations.Any(link => link.Destination is not null),
            "Both external links retain the fragment, and internal bookmarks still resolve.");
        TestAssert.True(after.Any(page => page.Images.Any(image => page.Content.Contains("/" + image.ResourceName + " Do", StringComparison.Ordinal)) &&
            page.Fonts.Any(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal))),
            "The authored normalization preserves composed math and picture paint.");
    }
}
