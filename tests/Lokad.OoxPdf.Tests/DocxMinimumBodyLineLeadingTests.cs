using System.IO.Compression;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;

namespace Lokad.OoxPdf.Tests;

internal static class DocxMinimumBodyLineLeadingTests
{
    public static void DocxDisabledAutomaticSpacingRetainsMinimumBaselinesAndNoteLinks()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(new TestFaceFontResolver(), mode, geometry);
            foreach (string fixture in new[] { "CompositionProbes/minimum-local-leading-font12-control", "note-body-after-8" })
            {
                var plain = DocxInlineCompositionTests.ReadMutation(fixture, mode, false, false);
                var expected = renderer.RenderPagesAsync(plain, null, default).ToBlockingEnumerable().ToArray();
                if (fixture == "note-body-after-8")
                    TestAssert.True(expected.Any(page => page.Annotations.Count != 0), "The control must include a note hit area.");

                foreach (var (side, value) in new[] { ("before", "0"), ("after", "false"), ("after", "off") })
                {
                    var source = DocxInlineCompositionTests.ReadMutation(fixture, mode, false, false, (xml, w, _) =>
                        xml.Root!.Element(w + "body")!.Elements(w + "p").First()
                            .Element(w + "pPr")!.Element(w + "spacing")!.SetAttributeValue(w + (side + "Autospacing"), value));
                    var actual = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
                    TestAssert.True(expected.Select(page => page.Content).SequenceEqual(actual.Select(page => page.Content)),
                        $"Explicitly disabling {side} spacing must preserve the baseline and paint in {fixture}/{mode}.");
                    TestAssert.True(expected.SelectMany(page => page.Annotations).SequenceEqual(actual.SelectMany(page => page.Annotations)),
                        $"Explicitly disabling {side} spacing must preserve the note hit area and destination in {fixture}/{mode}.");
                }
            }
        }
    }

    public static void DocxMinimumBodyLineLeadingKeepsCapacityAndParagraphTop()
    {
        var document = ReadFixture();
        var before = CreatePreserveLayout(document);
        TestAssert.True(DocxMinimumBodyLineLeading.TryCreateLayout(document, before, out var after), "A regular minimum-height line must qualify with complete actual note owners.");
        var a = Minimum(before); var z = Minimum(after);
        double excess = a.LineHeight!.Value - a.SingleLineHeight!.Value;
        TestAssert.True(excess > 0 && Math.Abs(a.BaselineY - z.BaselineY - excess) < .00001d, "The baseline uses measured positive minimum excess.");
        TestAssert.True(Math.Abs(a.BaselineY + a.FirstLineInsetPoints!.Value - z.BaselineY - z.FirstLineInsetPoints!.Value) < .00001d, "The authored paragraph top stays fixed.");
        TestAssert.Equal(a.LineHeight, z.LineHeight);
        TestAssert.Equal(before.Pages.Count, after.Pages.Count);
        TestAssert.True(ReferenceEquals(before.RelatedStories, after.RelatedStories), "Note line boxes and destinations retain their original layout.");
        TestAssert.True(before.Pages.Zip(after.Pages).All(pair => ReferenceEquals(pair.First.PlacedRelatedStories, pair.Second.PlacedRelatedStories)), "Placed notes retain their actual page and geometry.");
        TestAssert.True(DocxPageFootnoteNumbering.HasStableCompleteNoteOwners(document, before, after), "Minimum leading does not repaginate complete owners.");
        TestAssert.Equal(a.Text, z.Text);
        TestAssert.True(ReferenceEquals(a.Segments, z.Segments), "Horizontal positioning and glyph plans remain the same.");
    }

    public static void DocxMinimumBodyLineLeadingShadesNaturalLineWithoutChangingOccupiedSlots()
    {
        foreach (int minimum in new[] { 400, 560 })
        foreach (int after in new[] { 0, 80 })
        {
            var document = ReadFixture((xml, _) =>
            {
                var paragraph = Target(xml);
                var properties = paragraph.Element(Word + "pPr")!;
                properties.Add(new XElement(Word + "shd", new XAttribute(Word + "val", "clear"), new XAttribute(Word + "fill", "224466")));
                var spacing = properties.Element(Word + "spacing")!;
                spacing.SetAttributeValue(Word + "line", minimum);
                spacing.SetAttributeValue(Word + "after", after);
                var next = paragraph.ElementsAfterSelf(Word + "p").First();
                var nextProperties = next.Element(Word + "pPr")!;
                nextProperties.Add(new XElement(Word + "shd", new XAttribute(Word + "val", "clear"), new XAttribute(Word + "fill", "552233")));
            });
            var before = CreatePreserveLayout(document);
            TestAssert.True(DocxMinimumBodyLineLeading.TryCreateLayout(document, before, out var placed), "A shaded minimum paragraph retains the existing placement policy.");
            var original = Minimum(before); var actual = Minimum(placed);
            var paint = actual.ParagraphShadingFrame!.Value;
            TestAssert.True(Math.Abs(paint.Height - actual.SingleLineHeight!.Value - after / 20d) < .00001d,
                "Independent Word minimum-slot controls shade the natural line and joined after-spacing, leaving minimum leading unpainted.");
            TestAssert.Equal(original.LineHeight, actual.LineHeight);
            TestAssert.Equal(original.ParagraphShadingFrame!.Value.BaselineInset, paint.BaselineInset);
            TestAssert.True(Math.Abs(original.BaselineY + original.FirstLineInsetPoints!.Value - actual.BaselineY - actual.FirstLineInsetPoints!.Value) < .00001d,
                "The occupied paragraph top remains fixed while the background follows the natural line.");
            TestAssert.True(ReferenceEquals(original.Segments, actual.Segments) && ReferenceEquals(before.RelatedStories, placed.RelatedStories),
                "Shading changes no text advance, note geometry or resource ownership.");
        }
    }

    public static void DocxMinimumBodyLineLeadingKeepsRuleMarkerAndSlotGuards()
    {
        Action<XDocument, XDocument>[] guards = [
            (xml, _) => Target(xml).Element(Word + "pPr")!.Element(Word + "spacing")!.SetAttributeValue(Word + "lineRule", "exact"),
            (xml, _) => Target(xml).Element(Word + "pPr")!.Element(Word + "spacing")!.SetAttributeValue(Word + "lineRule", "auto"),
            (xml, _) => Target(xml).Descendants(Word + "rPr").First().Add(new XElement(Word + "vertAlign", new XAttribute(Word + "val", "superscript"))),
        ];
        foreach (var modify in guards)
        {
            var document = ReadFixture(modify); var before = CreatePreserveLayout(document);
            DocxMinimumBodyLineLeading.TryCreateLayout(document, before, out var fallback);
            TestAssert.True(ReferenceEquals(Minimum(before), Minimum(fallback)),
                "Exact/auto and unowned scripts retain the affected line; other measured paragraphs remain independent.");
        }
    }

    public static void DocxMinimumBodyLineLeadingKeepsEmissionAndPreserveGeometryCoherent()
    {
        var document = ReadFixture(); var original = Minimum(CreatePreserveLayout(document));
        DocxRenderer Renderer(OoxPdfDocxMarkupGeometryMode geometry) => new(new TestFaceFontResolver(), OoxPdfDocxMarkupMode.AllMarkup, geometry);
        var preserve = Renderer(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).InspectTextEmission(document);
        var word = Renderer(OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup).InspectTextEmission(document);
        double Baseline(DocxTextEmissionSnapshot snapshot) => snapshot.Lines.Single(l => l.StoryKind == "Body" && l.SourceBlockIndex == original.SourceBlockIndex).Segments.First().BaselineY;
        double excess = original.LineHeight!.Value - original.SingleLineHeight!.Value;
        TestAssert.True(Math.Abs(Baseline(preserve) - original.BaselineY) < .00001d, "Preserve output retains the original body baseline.");
        TestAssert.True(Math.Abs(Baseline(preserve) - Baseline(word) - excess) < .00001d, "The emitted baseline follows the same minimum-height layout rule.");
        var pages = Renderer(OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup).RenderPagesAsync(document, null, CancellationToken.None).ToBlockingEnumerable().ToArray();
        TestAssert.Equal(4, pages.Sum(p => p.Annotations.Count));
        TestAssert.Equal(4, pages.SelectMany(p => p.Annotations).Select(a => a.Destination).Distinct().Count());
        for (int i = 0; i < pages.Length; i++)
            TestAssert.True(pages[i].Annotations.All(a => a.Destination!.Value.PageIndex == i), "Text correction retains actual same-page note targets.");
        TestAssert.Equal("105", document.Paragraphs.First(p => p.InlineReferences.Count != 0).InlineReferences[0].DisplayText);
    }

    private static DocxTextLineLayout Minimum(DocxLayout layout) => layout.Pages.SelectMany(p => p.Items)
        .OfType<DocxTextLineLayout>().Single(l => l.Text.StartsWith("Public minimum body"));
    internal static DocxLayout CreatePreserveLayout(DocxDocument document)
    {
        var resolver = new TestFaceFontResolver();
        var measurer = DocxFontPlanTextMeasurer.CreateAsync(DocxFontPlan.Create(document, resolver, CancellationToken.None),
            resolver.Resolve(new FontRequest("Calibri", false, false)), CancellationToken.None, resolver).GetAwaiter().GetResult();
        return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, measurer, CancellationToken.None);
    }

    internal static void AssertLocalFallbacks(
        Func<int, int, Action<XDocument, XDocument>?, DocxDocument> read, int paragraphIndex)
    {
        Action<XElement>[] mutations =
        [
            paragraph => Spacing(paragraph).SetAttributeValue(Word + "before", "-80"),
            paragraph => Spacing(paragraph).SetAttributeValue(Word + "afterLines", "100"),
            paragraph => Spacing(paragraph).SetAttributeValue(Word + "beforeAutospacing", "1"),
            paragraph => paragraph.Element(Word + "pPr")!.Add(new XElement(Word + "contextualSpacing"),
                new XElement(Word + "pStyle", new XAttribute(Word + "val", "PublicMissingContextualStyle"))),
            paragraph => paragraph.Descendants(Word + "rPr").First().Add(
                new XElement(Word + "vertAlign", new XAttribute(Word + "val", "superscript"))),
        ];
        foreach (var mutate in mutations)
        {
            var document = read(4, 4, (xml, _) =>
                mutate(xml.Root!.Element(Word + "body")!.Elements(Word + "p").ElementAt(paragraphIndex)));
            var original = CreatePreserveLayout(document);
            var excluded = original.Pages.SelectMany(page => page.Items).OfType<DocxTextLineLayout>()
                .First(line => ReferenceEquals(line.SourceParagraph, document.Paragraphs[paragraphIndex]));
            TestAssert.True(DocxMinimumBodyLineLeading.TryCreateLayout(document, original, out var adjusted),
                "The local fallback keeps minimum-leading correction active elsewhere.");
            TestAssert.True(adjusted.Pages.SelectMany(page => page.Items).Any(item => ReferenceEquals(item, excluded)),
                "Unsupported spacing or an unowned script retains its original line.");
        }

        static XElement Spacing(XElement paragraph) => paragraph.Element(Word + "pPr")!.Element(Word + "spacing")!;
    }

    private static readonly XNamespace Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static XElement Target(XDocument xml) => xml.Descendants(Word + "p").Single(p => p.Descendants(Word + "t").Any(t => t.Value.StartsWith("Public minimum body")));
    private static DocxDocument ReadFixture(Action<XDocument, XDocument>? modify = null)
    {
        string input = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "note-complete-reserve-3.docx"));
        var parts = new Dictionary<string, string>();
        using (ZipArchive archive = ZipFile.OpenRead(input))
            foreach (var entry in archive.Entries) { using var reader = new StreamReader(entry.Open()); parts[entry.FullName] = reader.ReadToEnd(); }
        var xml = XDocument.Parse(parts["word/document.xml"]); var styles = XDocument.Parse(parts["word/styles.xml"]);
        var p = xml.Descendants(Word + "p").First(p => !p.Descendants(Word + "footnoteReference").Any() && p.Element(Word + "pPr")?.Element(Word + "spacing")?.Attribute(Word + "lineRule")?.Value == "atLeast");
        p.Descendants(Word + "sz").First().SetAttributeValue(Word + "val", "24");
        p.Element(Word + "pPr")!.Element(Word + "spacing")!.SetAttributeValue(Word + "line", "400");
        p.Descendants(Word + "t").First().Value = "Public minimum body AB.";
        modify?.Invoke(xml, styles);
        parts["word/document.xml"] = xml.ToString(); parts["word/styles.xml"] = styles.ToString();
        string temporary = TestFixtures.WriteTempPackage(".docx", parts);
        try { return DocxTests.ReadDocx(temporary, OoxPdfDocxMarkupMode.AllMarkup); }
        finally { File.Delete(temporary); }
    }
}
