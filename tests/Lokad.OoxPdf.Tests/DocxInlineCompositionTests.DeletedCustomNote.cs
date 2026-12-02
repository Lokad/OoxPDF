using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxOriginalDeletedCustomNoteMarkerKeepsFractionAndExactLink()
    {
        const string fixture = "CompositionProbes/math-custom-note-footnote-1";
        const OoxPdfDocxMarkupMode original = OoxPdfDocxMarkupMode.Original;
        var source = ReadDeletedMark(original);
        var paragraph = source.Paragraphs.Single(p => p.Equations.Count != 0);
        var reference = paragraph.InlineReferences.Single();
        var deletion = paragraph.Revisions.Single();
        TestAssert.Equal(DocxRevisionKind.Deletion, deletion.Kind);
        TestAssert.Equal("*", reference.CustomMarkText!);
        TestAssert.True(DocxCustomNoteMarkerOwners.TryGetSourceRun(reference,
            DocxCustomNoteMarkerOwners.IndexSourceRuns(paragraph.Runs, default), out var owner) &&
            ReferenceEquals(reference.Revision, deletion) && ReferenceEquals(owner.Revision, deletion) &&
            owner.LiteralNoteMarkerOffset == reference.TextOffsetInRun,
            "The restored mark and its reference both own the original deletion.");
        TestAssert.Equal(1, DocxMathParagraphPolicy.GetPreparationEquations(paragraph).Count);

        var diagnostics = new List<OoxPdfDiagnostic>();
        var control = Render(ReadMutation(fixture, original, false, false), original);
        var restored = Render(source, original, diagnostics.Add);
        AssertCustomMarkPaint(control, restored, 1);
        var restoredLink = BodyStarLinks(restored[0]).Single();
        var destination = restoredLink.Destination!.Value;
        TestAssert.Equal(0, destination.PageIndex);
        var noteStar = CustomMarkPhysicalGlyphs(restored[0]).Last(glyph => glyph.Text == "*");
        TestAssert.True(destination.Top is { } top && Math.Abs(top - noteStar.Y) < 20d,
            "The star links to its own printed footnote.");
        string text = ReadVisibleText(restored);
        TestAssert.Contains("Public destination Alpha.", text);
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
            "Restoring the literal mark cannot discard the adjacent fraction.");

        var final = ReadDeletedMark(OoxPdfDocxMarkupMode.Final);
        TestAssert.True(final.Paragraphs.SelectMany(p => p.InlineReferences).All(note => note.Id != "37"),
            "Final excludes the deleted reference.");
        var finalPages = Render(final, OoxPdfDocxMarkupMode.Final);
        string finalText = ReadVisibleText(finalPages);
        TestAssert.True(!finalText.Contains('*') && !finalText.Contains("Public destination Alpha.", StringComparison.Ordinal),
            "Final excludes both painted instances of the deleted mark and its note.");
        TestAssert.Contains("ratetime", finalText);
        TestAssert.Equal(3, finalPages.Sum(page => page.Annotations.Count(link => link.Destination is not null)));

        var split = ReadDeletedMark(original, split: true).Paragraphs.Single(p => p.Equations.Count != 0);
        TestAssert.True(split.InlineReferences.Single().CustomMarkText is null,
            "One deletion wrapper cannot transfer a mark across separate source runs.");

        var repeated = Render(ReadDeletedMark(original, repeatOwner: true), original);
        TestAssert.Contains("ratetime", ReadVisibleText(repeated));
        TestAssert.True(!BodyStarLinks(repeated[0]).Any(),
            "A repeated note ID cannot give the restored star an ambiguous link.");

        static DocxDocument ReadDeletedMark(OoxPdfDocxMarkupMode mode, bool split = false, bool repeatOwner = false) =>
            ReadMutation(fixture, mode, false, false, (xml, w, _) =>
            {
                var reference = xml.Descendants(w + "footnoteReference").Single(r => (string?)r.Attribute(w + "id") == "37");
                var originalRun = reference.Parent!;
                var run = new XElement(originalRun);
                var mark = run.Element(w + "t")!;
                mark.Name = w + "delText";
                var deletion = new XElement(w + "del", new XAttribute(w + "id", "903"),
                    new XAttribute(w + "author", "Public Probe"), new XAttribute(w + "date", "2024-01-02T03:04:05Z"), run);
                if (split)
                {
                    mark.Remove();
                    deletion.Add(new XElement(w + "r", run.Element(w + "rPr"), mark));
                }
                originalRun.ReplaceWith(deletion);
                if (repeatOwner)
                {
                    var other = xml.Descendants(w + "footnoteReference").Single(r => (string?)r.Attribute(w + "id") == "4");
                    other.SetAttributeValue(w + "id", "37");
                    other.SetAttributeValue(w + "customMarkFollows", "1");
                    other.AddAfterSelf(new XElement(w + "t", "#"));
                }
            });

        static PdfPage[] Render(DocxDocument source, OoxPdfDocxMarkupMode mode, Action<OoxPdfDiagnostic>? sink = null) =>
            new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .RenderPagesAsync(source, sink, default).ToBlockingEnumerable().ToArray();

        static string ReadVisibleText(PdfPage[] pages) =>
            string.Concat(pages.SelectMany(CustomMarkPhysicalGlyphs).Select(glyph => glyph.Text));

        static IEnumerable<PdfLinkAnnotation> BodyStarLinks(PdfPage page)
        {
            var star = CustomMarkPhysicalGlyphs(page).First(glyph => glyph.Text == "*");
            return page.Annotations.Where(link => link.Destination is not null &&
                star.X >= link.X && star.X <= link.X + link.Width &&
                star.Y >= link.Y && star.Y <= link.Y + link.Height);
        }
    }
}
