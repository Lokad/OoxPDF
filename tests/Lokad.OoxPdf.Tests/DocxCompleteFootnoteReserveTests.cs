using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;

namespace Lokad.OoxPdf.Tests;

internal static class DocxCompleteFootnoteReserveTests
{
    public static void DocxCompleteFootnoteReserveReclaimsRowsWithoutMovingNotes()
    {
        foreach (int initialCount in new[] { 2, 3 })
        {
            DocxDocument source = ReadFixture(initialCount);
            DocxLayoutSnapshot before = Inspect(source, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
            DocxLayoutSnapshot after = Inspect(source, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            int Spacers(DocxLayoutPageSnapshot p) => p.Items.Count(i => i.SourceBlockIndex >= initialCount && i.SourceBlockIndex < initialCount + 36);
            TestAssert.Equal(2, after.Pages.Count);
            TestAssert.Equal(36, after.Pages.Sum(Spacers));
            TestAssert.Equal(Spacers(before.Pages[0]), Spacers(after.Pages[0]));
            TestAssert.Equal(PageBodyPositions(before), PageBodyPositions(after));
            TestAssert.Equal(NotePlacements(before), NotePlacements(after));
            TestAssert.Equal("105", source.Paragraphs.First(p => p.InlineReferences.Count != 0).InlineReferences[0].DisplayText);
            var pages = new DocxRenderer(new TestFaceFontResolver(), OoxPdfDocxMarkupMode.AllMarkup,
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup).RenderPagesAsync(source, null, CancellationToken.None).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(4, pages.Sum(p => p.Annotations.Count));
            for (int i = 0; i < pages.Length; i++)
            {
                TestAssert.Equal(i == 0 ? initialCount : 4 - initialCount, pages[i].Annotations.Count);
                TestAssert.Equal(pages[i].Annotations.Count, pages[i].Annotations.Select(a => a.Destination).Distinct().Count());
                TestAssert.True(pages[i].Annotations.All(a => a.Destination!.Value.PageIndex == i), "Reclaimed rows retain every marker's actual note destination page.");
            }
        }
    }

    public static void DocxCompleteFootnoteReserveKeepsUnqualifiedStories()
    {
        Action<XDocument, XDocument>[] guards = [
            (_, notes) => notes.Root!.Elements(Word + "footnote").Single(n => (string?)n.Attribute(Word + "type") == "separator").Remove(),
            (_, notes) => notes.Root!.Elements(Word + "footnote").First(n => n.Attribute(Word + "type") is null)
                .Descendants(Word + "t").First().Value += string.Concat(Enumerable.Repeat(" Public wrapped note.", 25)),
            (xml, _) => xml.Descendants(Word + "p").First().Element(Word + "pPr")!.Add(new XElement(Word + "keepNext")),
            (xml, _) => xml.Descendants(Word + "footnotePr").Single().Element(Word + "pos")!.SetAttributeValue(Word + "val", "beneathText")
        ];
        foreach (var modify in guards)
        {
            DocxDocument source = ReadFixture(2, modify);
            var preserve = Inspect(source, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
            var word = Inspect(source, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            TestAssert.Equal(PageBodyPositions(preserve), PageBodyPositions(word));
            TestAssert.Equal(NotePlacements(preserve), NotePlacements(word));
        }
    }

    public static void DocxCompleteFootnoteReserveRejectsChangedCompleteOwnerPages()
    {
        DocxDocument document = ReadFixture(2);
        var engine = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        DocxLayout first = engine.Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        TestAssert.True(DocxPageFootnoteNumbering.HasStableCompleteNoteOwners(document, first, first), "Witness must have complete same-page owners.");
        var swapped = first with { Pages = first.Pages.Reverse().ToArray() };
        TestAssert.True(DocxPageFootnoteNumbering.HasCompleteNoteOwners(document, swapped), "Moving a whole page keeps markers together with their notes.");
        TestAssert.True(!DocxPageFootnoteNumbering.HasStableCompleteNoteOwners(document, first, swapped), "A reserve retry may reclaim rows but cannot relocate complete marker/note pairs to another page.");
        TestAssert.True(!DocxPageFootnoteNumbering.HasStableCompleteNoteOwners(document, first, first with { Pages = [.. first.Pages, first.Pages[0]] }), "Page-count changes retain fallback.");
    }

    public static void DocxExactTableRowSharesTheMeasuredFootnoteHeadWhenItFits()
    {
        foreach (var (mode, geometry) in new[]
        {
            (OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout),
            (OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
        })
        foreach (bool fits in new[] { true, false })
        {
            DocxDocument source = ReadExactTableFixture(mode, fits ? 160 : 220);
            var pages = new DocxRenderer(new TestFaceFontResolver(), mode, geometry)
                .RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            int ownerPage = fits ? 0 : 1;
            TestAssert.True(pages.Length == ownerPage + 1, $"Expected {ownerPage + 1} pages for {mode}, fits={fits}. Got {pages.Length}.");
            PortableRenderingTests.ReadPaintedSourceLabel(pages[0], "PRECEDING ROW");
            PortableRenderingTests.ReadPaintedSourceLabel(pages[ownerPage], "NOTE OWNER");
            PortableRenderingTests.ReadPaintedSourceLabel(pages[ownerPage], "Public destination Alpha.");
            TestAssert.Contains("NOTE OWNER1", DocxPageFootnoteNumberingTests.DecodeText(pages[ownerPage]));
            var link = pages[ownerPage].Annotations.Single();
            TestAssert.Equal(ownerPage, link.Destination!.Value.PageIndex);
            if (!fits)
            {
                TestAssert.Equal(0, pages[0].Annotations.Count);
                string firstPage = DocxPageFootnoteNumberingTests.DecodeText(pages[0]);
                TestAssert.DoesNotContain("NOTE OWNER", firstPage);
                TestAssert.DoesNotContain("Public destination Alpha.", firstPage);
            }
        }
    }

    public static void DocxRegisteredTableSeparatorUsesTheSameExactPitchForAdmissionAndPaint()
    {
        foreach (var (mode, geometry) in new[]
        {
            (OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout),
            (OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
        })
        foreach (var (registered, bottomMargin, expectedOwnerPage) in new[] { (true, 240, 0), (true, 242, 1), (false, 240, 1) })
        {
            var source = ReadExactTableFixture(mode, bottomMargin, useInheritedSeparator: true, registerSeparator: registered);
            var renderer = new DocxRenderer(new TestFaceFontResolver(), mode, geometry);
            var snapshot = renderer.InspectLayout(source);
            var pages = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.True(expectedOwnerPage + 1 == pages.Length,
                $"Unexpected page count for {mode}, registered={registered}, bottom={bottomMargin}.");
            PortableRenderingTests.ReadPaintedSourceLabel(pages[expectedOwnerPage], "NOTE OWNER");
            PortableRenderingTests.ReadPaintedSourceLabel(pages[expectedOwnerPage], "Public destination Alpha.");
            TestAssert.Equal(expectedOwnerPage, pages[expectedOwnerPage].Annotations.Single().Destination!.Value.PageIndex);
            if (registered)
                PortableRenderingTests.ReadPaintedSourceLabel(pages[0], "PRECEDING ROW");
            if (expectedOwnerPage == 0)
            {
                var placed = snapshot.Pages[0].PlacedRelatedStories;
                var separator = placed.Single(story => story.Type == "separator");
                var note = placed.Single(story => story.Id == "37");
                TestAssert.Equal(12d, separator.Height);
                TestAssert.True(Math.Abs(separator.TopY - note.TopY - 12d) < .001d,
                    "The registered head occupies one inherited slot before the complete note.");
            }
            else
            {
                TestAssert.Equal(0, pages[0].Annotations.Count);
                TestAssert.Equal(0, snapshot.Pages[0].PlacedRelatedStories.Count);
            }
        }
    }

    private static DocxDocument ReadExactTableFixture(OoxPdfDocxMarkupMode mode, int bottomMargin,
        bool useInheritedSeparator = false, bool registerSeparator = false) => ReadFixture(2, (document, notes) =>
    {
        XElement body = document.Root!.Element(Word + "body")!;
        XElement section = body.Element(Word + "sectPr")!;
        section.Element(Word + "pgSz")!.SetAttributeValue(Word + "h", 1840);
        var margins = section.Element(Word + "pgMar")!;
        margins.SetAttributeValue(Word + "top", 400);
        margins.SetAttributeValue(Word + "bottom", bottomMargin);
        margins.SetAttributeValue(Word + "header", 0);
        margins.SetAttributeValue(Word + "footer", 0);
        section.Element(Word + "footnotePr")!.Remove();
        var table = new XElement(Word + "tbl",
            new XElement(Word + "tblGrid", new XElement(Word + "gridCol", new XAttribute(Word + "w", 4800))),
            Row("FIRST ROW"), Row("PRECEDING ROW"),
            Row("NOTE OWNER", new XElement(Word + "footnoteReference", new XAttribute(Word + "id", 37))));
        if (useInheritedSeparator)
            foreach (var run in table.Descendants(Word + "r"))
                run.AddFirst(new XElement(Word + "rPr", new XElement(Word + "sz", new XAttribute(Word + "val", 24))));
        body.ReplaceNodes(table, section);

        foreach (var note in notes.Root!.Elements().ToArray())
        {
            if ((string?)note.Attribute(Word + "type") == "separator")
                note.Element(Word + "p")!.ReplaceNodes(useInheritedSeparator ? null : Properties(200, 160),
                    new XElement(Word + "r", new XElement(Word + "separator")));
            else if ((string?)note.Attribute(Word + "id") == "37")
                note.Element(Word + "p")!.Element(Word + "pPr")!.ReplaceWith(Properties(240));
            else if (note.Attribute(Word + "type") is null)
                note.Remove();
        }
    }, mode, useInheritedSeparator ? parts =>
    {
        XDocument styles = XDocument.Parse(parts["word/styles.xml"]);
        XElement defaults = styles.Root!.Element(Word + "docDefaults")!;
        defaults.Descendants(Word + "sz").Single().SetAttributeValue(Word + "val", 28);
        defaults.Add(new XElement(Word + "pPrDefault", Properties(240)));
        parts["word/styles.xml"] = styles.ToString();
        if (registerSeparator)
        {
            XDocument settings = XDocument.Parse(parts["word/settings.xml"]);
            settings.Root!.Element(Word + "footnotePr")!.Add(new XElement(Word + "footnote", new XAttribute(Word + "id", -1)));
            parts["word/settings.xml"] = settings.ToString();
        }
    } : null);

    private static XElement Properties(int line, int after = 0) => new(Word + "pPr",
        new XElement(Word + "spacing", new XAttribute(Word + "line", line),
            new XAttribute(Word + "lineRule", "exact"), new XAttribute(Word + "after", after)));

    private static XElement Row(string label, XElement? reference = null) => new(Word + "tr",
        new XElement(Word + "trPr", new XElement(Word + "trHeight",
            new XAttribute(Word + "val", 240), new XAttribute(Word + "hRule", "exact"))),
        new XElement(Word + "tc", new XElement(Word + "p", Properties(240),
            new XElement(Word + "r", new XElement(Word + "t", label)),
            reference is null ? null : new XElement(Word + "r", reference))));

    private static DocxLayoutSnapshot Inspect(DocxDocument source, OoxPdfDocxMarkupGeometryMode geometry) =>
        new DocxRenderer(new TestFaceFontResolver(), OoxPdfDocxMarkupMode.AllMarkup, geometry).InspectLayout(source);

    private static string NotePlacements(DocxLayoutSnapshot snapshot) => JsonSerializer.Serialize(snapshot.Pages.SelectMany((p, i) =>
        p.PlacedRelatedStories.Select(n => new { Page = i, n.Id, n.Type, n.TopY, n.Height, n.ContentTopOffset, n.ContentHeight, n.SeparatorY })));

    private static string PageBodyPositions(DocxLayoutSnapshot snapshot) => JsonSerializer.Serialize(snapshot.Pages.Select(p =>
        p.Items.Select(i => new { i.SourceBlockIndex, i.SourceLineIndex, i.X, i.Y, i.Height })));

    private static readonly XNamespace Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static DocxDocument ReadFixture(int initialCount, Action<XDocument, XDocument>? modify = null,
        OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.AllMarkup,
        Action<Dictionary<string, string>>? modifyOtherParts = null)
    {
        string input = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", $"note-complete-reserve-{initialCount}.docx"));
        if (modify is null) return DocxTests.ReadDocx(input, mode);
        var parts = new Dictionary<string, string>();
        using (ZipArchive archive = ZipFile.OpenRead(input))
            foreach (var entry in archive.Entries) { using var reader = new StreamReader(entry.Open()); parts[entry.FullName] = reader.ReadToEnd(); }
        XDocument xml = XDocument.Parse(parts["word/document.xml"]), notes = XDocument.Parse(parts["word/footnotes.xml"]);
        modify(xml, notes);
        parts["word/document.xml"] = xml.ToString(); parts["word/footnotes.xml"] = notes.ToString();
        modifyOtherParts?.Invoke(parts);
        string temporary = TestFixtures.WriteTempPackage(".docx", parts);
        try { return DocxTests.ReadDocx(temporary, mode); }
        finally { File.Delete(temporary); }
    }
}
