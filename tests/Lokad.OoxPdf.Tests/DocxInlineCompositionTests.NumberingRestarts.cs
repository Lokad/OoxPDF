using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxListRestartsUseAbstractTriggersAcrossBodyAndCells()
    {
        (string? Restart, string? OverrideRestart, int? Start, bool BulletRoot, string Expected)[] cases =
        [
            (null, null, null, false, "ITEM-3 ITEM-4 ITEM-3 ITEM-3 ITEM-3"),
            ("0", null, null, false, "ITEM-3 ITEM-4 ITEM-5 ITEM-6 ITEM-7"),
            ("1", null, null, false, "ITEM-3 ITEM-4 ITEM-5 ITEM-3 ITEM-4"),
            ("1", "0", null, false, "ITEM-3 ITEM-4 ITEM-5 ITEM-3 ITEM-4"),
            ("2", null, null, false, "ITEM-3 ITEM-4 ITEM-3 ITEM-3 ITEM-3"),
            ("3", null, null, false, "ITEM-3 ITEM-4 ITEM-3 ITEM-3 ITEM-3"),
            ("0", null, 7, false, "ITEM-7 ITEM-8 ITEM-9 ITEM-10 ITEM-11"),
            ("1", null, 7, false, "ITEM-7 ITEM-8 ITEM-9 ITEM-7 ITEM-8"),
            ("1", null, null, true, "ITEM-3 ITEM-4 ITEM-5 ITEM-3 ITEM-4")
        ];
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (var test in cases)
        {
            var document = ReadListRestart(mode, test.Restart, test.OverrideRestart, test.Start, test.BulletRoot);
            var labels = NumberedCounterParagraphs(document).Where(p => p.ListLabel!.Level == 2)
                .Select(p => p.ListLabel!.Text);
            TestAssert.Equal(test.Expected, string.Join(" ", labels));
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var page = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true,
                includeTextTransforms: true, honorActualText: false);
            var lines = shows.GroupBy(show => show.Y).Select(line =>
                (Text: string.Concat(line.OrderBy(show => show.X).Select(show => show.Text)),
                    X: line.Min(show => show.X), Y: line.Key)).ToArray();
            var markers = lines.SelectMany(line => Regex.Matches(line.Text, @"ITEM-\d+")
                .Select(match => (match.Value, line.X, line.Y))).ToArray();
            TestAssert.Equal(test.Expected, string.Join(" ", markers.Select(item => item.Value)));
            TestAssert.True(markers.All(item => item.X >= 0d && item.X < page.Width &&
                item.Y > 0d && item.Y < page.Height), "Every numbered body or cell item remains on the page.");
        }
    }

    public static void DocxReviewListRestartKeepsOriginalAndCurrentTimelines()
    {
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.AllMarkup;
        foreach (bool bulletRoot in new[] { false, true })
        {
            var document = ReadListRestart(mode, "1", null, null, bulletRoot, insertedRoot: true);
            var paragraphs = NumberedCounterParagraphs(document);
            var items = paragraphs.Where(p => p.ListLabel!.Level == 2).Select(p => p.ListLabel!).ToArray();
            TestAssert.Equal("ITEM-3 ITEM-4 ITEM-5 ITEM-3 ITEM-4", string.Join(" ", items.Select(p => p.Text)));
            TestAssert.True(items.Take(3).All(item => item.NumberingChange is null),
                "An insertion cannot change preceding counters.");
            TestAssert.Equal("ITEM-6", items[3].NumberingChange?.PreviousText);
            TestAssert.Equal("ITEM-7", items[4].NumberingChange?.PreviousText);
            TestAssert.True(paragraphs[6].ParagraphMarkRun!.Revisions.Any(revision =>
                ReferenceEquals(revision, items[3].NumberingChange?.SourceMark)),
                "The changed counter belongs to the inserting paragraph mark.");
            TestAssert.True(ReferenceEquals(items[3].NumberingChange?.SourceMark, items[4].NumberingChange?.SourceMark),
                "Both successor counters use the same insertion.");
        }

        var never = ReadListRestart(mode, "0", null, null, bulletRoot: true, insertedRoot: true);
        TestAssert.True(NumberedCounterParagraphs(never).Where(p => p.ListLabel!.Level == 2)
            .All(p => p.ListLabel!.NumberingChange is null), "A nonrestarting level keeps both timelines in sync.");
    }

    public static void DocxListSectionRestartUsesSourceBoundariesAndResetsBothTimelines()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (var (flag, expected) in new[]
        {
            ("1", "ITEM-7 ITEM-8 ITEM-9 ITEM-10 ITEM-7"),
            ("0", "ITEM-7 ITEM-8 ITEM-9 ITEM-10 ITEM-11")
        })
        {
            var document = ReadListRestart(mode, "0", null, 7, bulletRoot: false, restartAtSection: flag);
            var labels = NumberedCounterParagraphs(document).Where(p => p.ListLabel!.Level == 2).Select(p => p.ListLabel!.Text);
            TestAssert.Equal(expected, string.Join(" ", labels));

            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var pages = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(3, pages.Length);
            var painted = pages.SelectMany(page => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true,
                    includeTextTransforms: true, honorActualText: false).GroupBy(show => show.Y)
                .SelectMany(line => Regex.Matches(string.Concat(line.OrderBy(show => show.X).Select(show => show.Text)), @"ITEM-\d+")
                    .Select(match => match.Value)));
            TestAssert.Equal(expected, string.Join(" ", painted));
        }

        var review = ReadListRestart(OoxPdfDocxMarkupMode.AllMarkup, "1", null, null, bulletRoot: false,
            insertedRoot: true, restartAtSection: "true");
        var markers = NumberedCounterParagraphs(review).Where(p => p.ListLabel!.Level == 2).Select(p => p.ListLabel!).ToArray();
        TestAssert.Equal("ITEM-6", markers[3].NumberingChange?.PreviousText);
        TestAssert.Equal("ITEM-3", markers[4].Text);
        TestAssert.True(markers[4].NumberingChange is null, "The shared section restart reunites the original and current counters.");
    }

    public static void DocxListMarkerSuppressionRetainsParagraphAndCellPaint()
    {
        const string forward = "PHANTOM-%3/%4";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var control = Render(WithLevelText("", null));
            foreach (var (value, nullValue, format, inspected) in new (string? Value, string? Null, string Format, string Inspect)[]
            {
                (null, "1", "decimal", string.Empty),
                (forward, null, "decimal", forward),
                ("%3", null, "none", "%3")
            })
            {
                var document = WithLevelText(value, nullValue, format);
                var markers = NumberedCounterParagraphs(document).Where(p => p.ListLabel!.Level == 2)
                    .Select(p => p.ListLabel!).ToArray();
                TestAssert.Equal(5, markers.Length);
                TestAssert.True(markers.All(marker => marker.Text.Length == 0 && marker.LevelTextValue == inspected),
                    "Suppressed list paint preserves its source level and template.");
                TestAssert.Equal(control, Render(document));
            }
            TestAssert.Equal(Render(WithLevelText("ITEM-%3", null)), Render(WithLevelText("ITEM-%3", "true")));
            TestAssert.Equal(Render(WithLevelText("APPENDIX", null)), Render(WithLevelText("APPENDIX", null, "none")));

            var ancestor = WithLevelText("ITEM-%1/%3", null, suppressRoot: true);
            TestAssert.Equal("ITEM-/3", NumberedCounterParagraphs(ancestor).First(p => p.ListLabel!.Level == 2).ListLabel!.Text);
            var legal = WithLevelText("ITEM-%1/%3", null, suppressRoot: true, legal: true);
            TestAssert.Equal("ITEM-/3", NumberedCounterParagraphs(legal).First(p => p.ListLabel!.Level == 2).ListLabel!.Text);
            TestAssert.True(string.Equals(Render(ancestor), Render(legal), StringComparison.Ordinal),
                "Legal numbering does not add a counter for a suppressed ancestor.");

            string Render(DocxDocument document) =>
                renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single().Content;

            DocxDocument WithLevelText(string? value, string? nullValue, string format = "decimal",
                bool suppressRoot = false, bool legal = false) =>
                ReadListRestart(mode, null, null, null, false, changeLeaf: leaf =>
                {
                    XNamespace w = leaf.Name.Namespace;
                    leaf.Element(w + "numFmt")!.SetAttributeValue(w + "val", format);
                    var text = leaf.Element(w + "lvlText")!;
                    text.SetAttributeValue(w + "val", value);
                    text.SetAttributeValue(w + "null", nullValue);
                    if (legal) text.AddBeforeSelf(new XElement(w + "isLgl"));
                }, suppressRoot: suppressRoot);
        }
    }

    private static DocxDocument ReadListRestart(OoxPdfDocxMarkupMode mode, string? restart, string? overrideRestart,
        int? start, bool bulletRoot, bool insertedRoot = false, Action<XElement>? changeLeaf = null, bool suppressRoot = false,
        string? restartAtSection = null)
    {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XElement Value(string name, object value) => new(w + name, new XAttribute(w + "val", value));

        return ReadMutation("CompositionProbes/numbering-mark-plain-body", mode, false, false, (xml, _, _) =>
        {
            var body = xml.Root!.Element(w + "body")!;
            var section = new XElement(body.Element(w + "sectPr")!);
            body.RemoveNodes();
            int[] levels = [0, 1, 2, 2, 1, 2, 0, 2, 1, 2];
            for (int i = 0; i < levels.Length; i++)
            {
                var properties = new XElement(w + "pPr", new XElement(w + "numPr", Value("ilvl", levels[i]), Value("numId", 1)));
                if (i == 6 && insertedRoot)
                    properties.Add(new XElement(w + "rPr", new XElement(w + "ins", new XAttribute(w + "id", 1),
                        new XAttribute(w + "author", "Public reviewer"), new XAttribute(w + "date", "2026-10-17T00:00:00Z"))));
                if (restartAtSection is not null && i == 3) properties.AddFirst(new XElement(w + "pageBreakBefore"));
                if (restartAtSection is not null && i == 7) properties.Add(new XElement(section));
                var paragraph = new XElement(w + "p", properties,
                    new XElement(w + "r", new XElement(w + "t", $"Source {i + 1:00} visible item")));
                body.Add(i == 5 ? new XElement(w + "tbl",
                    new XElement(w + "tblPr", new XElement(w + "tblW", new XAttribute(w + "w", 8400),
                        new XAttribute(w + "type", "dxa")), new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed"))),
                    new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", 8400))),
                    new XElement(w + "tr", new XElement(w + "tc", paragraph))) : paragraph);
            }
            body.Add(section);
        }, packageChange: archive =>
        {
            XElement Level(int level, string? trigger)
            {
                bool bullet = bulletRoot && level == 0;
                return new XElement(w + "lvl", new XAttribute(w + "ilvl", level),
                    Value("start", level == 2 ? 3 : 1),
                    Value("numFmt", bullet ? "bullet" : level == 0 && suppressRoot ? "none" : "decimal"),
                    trigger is null ? null : Value("lvlRestart", trigger), Value("suff", "space"),
                    Value("lvlText", level == 2 ? "ITEM-%3" : bullet ? "ROOT" : "UP-%" + (level + 1)),
                    new XElement(w + "pPr", new XElement(w + "ind", new XAttribute(w + "left", 600 + 480 * level),
                        new XAttribute(w + "hanging", 600))));
            }
            var concrete = new XElement(w + "num", new XAttribute(w + "numId", 1), Value("abstractNumId", 0));
            if (start is not null || overrideRestart is not null)
                concrete.Add(new XElement(w + "lvlOverride", new XAttribute(w + "ilvl", 2),
                    start is { } value ? Value("startOverride", value) : null,
                    overrideRestart is not null ? Level(2, overrideRestart) : null));
            var leaf = Level(2, restart);
            changeLeaf?.Invoke(leaf);
            var numbering = new XElement(w + "numbering",
                new XElement(w + "abstractNum", new XAttribute(w + "abstractNumId", 0), Level(0, null),
                    Level(1, null), leaf), concrete);
            if (restartAtSection is not null)
            {
                XNamespace w15 = OoxNamespaces.Office2012WordNamespace;
                numbering.SetAttributeValue(XNamespace.Xmlns + "w15", w15.NamespaceName);
                numbering.SetAttributeValue(OoxNamespaces.MarkupCompatibilityNamespace + "Ignorable", "w15");
                numbering.Element(w + "abstractNum")!.SetAttributeValue(w15 + "restartNumberingAfterBreak", restartAtSection);
            }
            archive.GetEntry("word/numbering.xml")!.Delete();
            using var output = archive.CreateEntry("word/numbering.xml").Open();
            numbering.Save(output);
        });
    }
}
