using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxInlineCompositionNumberingMarksRequireActualSourceOwners()
    {
        var document = DocxTests.ReadDocx(NumberingMarkCase("list-decoration-mark-inserted.docx"), OoxPdfDocxMarkupMode.AllMarkup);
        var paragraph = document.FooterParagraphs.First(p => p.ListLabel?.Text == "1.");
        var mark = paragraph.ParagraphMarkRun;
        TestAssert.True(mark is not null, "A numbered paragraph retains its actual inserted mark independently of text runs.");
        var insertion = paragraph.Revisions.Single(r => r.Kind == DocxRevisionKind.Insertion);
        TestAssert.True(mark!.Revisions.Any(r => ReferenceEquals(r, insertion)), "The mark owns the original source revision object.");
        TestAssert.True(!DocxInlineContent.HasSupportedRunRevisionOwners(paragraph.Revisions, paragraph.Runs, default),
            "Ordinary text runs cannot stand in for an inserted paragraph mark.");
        TestAssert.True(DocxInlineContent.HasSupportedSourceOwner(paragraph), "The captured mark owns its actual source revision.");
        TestAssert.True(!DocxInlineContent.HasSupportedSourceOwner(paragraph with { ParagraphMarkRun = null }),
            "A missing paragraph mark cannot own its insertion.");
        TestAssert.True(DocxInlineContent.HasSupportedSourceOwner(paragraph with { ListLabel = null }),
            "Suppressing painted numbering does not erase its actual source owner.");
        foreach (var invalid in new[]
        {
            mark with { Revisions = [insertion with { }] },
            mark with { SourceRunIndex = 0 },
            mark with { Text = "ordinary text" }
        })
            TestAssert.True(!DocxInlineContent.HasSupportedSourceOwner(paragraph with { ParagraphMarkRun = invalid }),
                "Value-equal or misplaced metadata cannot manufacture a source owner.");
        foreach (var invalid in new[] { insertion with { SourceElement = "pPrChange" },
            insertion with { PropertyChangeFamily = DocxRevisionPropertyFamily.Run } })
            TestAssert.True(!DocxInlineContent.HasSupportedSourceOwner(paragraph with
                { Revisions = [invalid], ParagraphMarkRun = mark with { Revisions = [invalid] } }),
                "Wrong source elements or property-change families cannot manufacture insertion ownership.");
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        TestAssert.Throws<OperationCanceledException>(() => DocxInlineContent.HasSupportedSourceOwner(paragraph, token: cancellation.Token));
    }

    public static void DocxInlineCompositionNumberingMarkOwnersKeepVisibleContent()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Native comparison uses installed Word-compatible math fonts.");
        CheckNumberingMarkContent(null);
    }

    public static void DocxHiddenNumberedParagraphMarkJoinsTextAndPreservesCounterAndSpacing()
    {
        foreach (var mode in HiddenMarkProbeModes)
        {
            var hidden = Render(hiddenMark: true);
            var visible = Render(hiddenMark: false);
            TestAssert.True(NumberLabels(hidden, ["1.", "2.", "3.", "4."]).SequenceEqual(["1.", "3.", "4.", "1.", "3.", "4."]),
                "Both joined items count without painting a second list number.");
            TestAssert.True(NumberLabels(visible, ["1.", "2.", "3.", "4."]).SequenceEqual(["1.", "2.", "3.", "4.", "1.", "2.", "3.", "4."]),
                "An explicitly visible mark preserves both centered items and their number.");
            var joinedAlpha = FindWord(hidden, "Alpha");
            var joinedOmega = FindWord(hidden, "Omega");
            var separateAlpha = FindWord(visible, "Alpha");
            var separateOmega = FindWord(visible, "Omega");
            TestAssert.True(Math.Abs(joinedAlpha.Y - joinedOmega.Y) < 0.02d &&
                Math.Abs(joinedAlpha.X - separateAlpha.X) < 0.02d && joinedOmega.X >= joinedAlpha.X &&
                joinedOmega.X < separateOmega.X - 100d && separateOmega.Y < separateAlpha.Y,
                "The joined text uses the first item's left line while the visible control centers Omega on a new line.");
            string joinedText = string.Concat(hidden.Where(ink => Math.Abs(ink.Y - joinedAlpha.Y) < 0.02d &&
                ink.Text.Trim() != "1.").Select(ink => ink.Text)).Trim();
            TestAssert.Equal("AlphaOmega", joinedText);

            var beta = hidden.Where(ink => ink.Text.Trim() == "Beta").ToArray();
            var gamma = hidden.Where(ink => ink.Text.Trim() == "Gamma").ToArray();
            TestAssert.Equal(2, beta.Length);
            TestAssert.Equal(2, gamma.Length);
            var delta = FindWord(hidden, "Delta");
            foreach (var (index, baseline) in new[] { (0, joinedAlpha.Y), (1, delta.Y) })
            {
                double normalPitch = beta[index].Y - gamma[index].Y;
                TestAssert.True(Math.Abs(baseline - beta[index].Y - normalPitch - 24d) < 0.2d,
                    "The visible or empty joined item's 24pt after-spacing survives the consumed mark.");
            }

            foreach (string wrapper in new[] { "customXml", "sdt" })
                TestAssert.True(hidden.SequenceEqual(Render(hiddenMark: true, wrapper)),
                    $"The body paragraph pair retains its labels and positions inside {wrapper} in {mode}.");

            var separateControls = Render(hiddenMark: true, "sdt", separateControls: true);
            TestAssert.True(NumberLabels(separateControls, ["1.", "2.", "3.", "4."]).SequenceEqual(["1.", "2.", "3.", "4.", "1.", "3.", "4."]) &&
                FindWord(separateControls, "Alpha") == separateAlpha && FindWord(separateControls, "Omega") == separateOmega,
                "Separate controls keep their own paragraph marks and retain the following list.");

            HiddenMarkInk[] Render(bool hiddenMark, string? wrapper = null, bool separateControls = false)
            {
                XElement first = HiddenMarkParagraph("Alpha", 1, hiddenMark: hiddenMark);
                XElement second = HiddenMarkParagraph("Omega", 1, alignment: "center", after: 480);
                XNamespace w = HiddenMarkWord;
                XElement[] leading = (wrapper, separateControls) switch
                {
                    ("customXml", _) => [new XElement(w + "customXml", new XAttribute(w + "element", "HiddenMarkProbe"), first, second)],
                    ("sdt", true) => [RichText(801, first), RichText(802, second)],
                    ("sdt", false) => [RichText(801, first, second)],
                    _ => [first, second]
                };
                return RenderHiddenParagraphMarkProbe(mode,
                    [
                        .. leading,
                        HiddenMarkParagraph("Beta", 1), HiddenMarkParagraph("Gamma", 1),
                        HiddenMarkParagraph("Second list:"),
                        HiddenMarkParagraph("Delta", 2, hiddenMark: hiddenMark),
                        HiddenMarkParagraph("", 2, alignment: "center", after: 480),
                        HiddenMarkParagraph("Beta", 2), HiddenMarkParagraph("Gamma", 2)
                    ],
                    [HiddenMarkAbstractList(0, [(1, "%1.")], 720, 360), HiddenMarkList(1, 0), HiddenMarkList(2, 0, restart: 1)]);

                XElement RichText(int id, params XElement[] paragraphs) => new(w + "sdt",
                    new XElement(w + "sdtPr", new XElement(w + "id", new XAttribute(w + "val", id)), new XElement(w + "richText")),
                    new XElement(w + "sdtContent", paragraphs));
            }
        }
    }

    public static void DocxHiddenEmptyListMarksKeepTheVisibleHeadingAndClauseOwners()
    {
        foreach (var mode in HiddenMarkProbeModes)
        {
            var hiddenHeading = Render(hiddenMark: true);
            var visibleHeading = Render(hiddenMark: false);
            var inventory = new[] { "6.", "6.1", "6.1.1", "7." };
            TestAssert.True(NumberLabels(hiddenHeading, inventory).SequenceEqual(["6.", "6.1", "6.1.1"]),
                "The heading absorbs the empty numbered paragraph and the hidden leading list marks stay unpainted.");
            TestAssert.True(NumberLabels(visibleHeading, inventory).SequenceEqual(["6.", "6.1", "6.1", "6.1.1"]),
                "Making the heading's mark visible exposes just the authored visible empty item.");
            double hiddenGap = FindWord(hiddenHeading, "GENERAL").Y - FindWord(hiddenHeading, "Except").Y;
            double visibleGap = FindWord(visibleHeading, "GENERAL").Y - FindWord(visibleHeading, "Except").Y;
            double normalPitch = FindWord(hiddenHeading, "war,").Y - FindWord(hiddenHeading, "Text after").Y;
            TestAssert.True(normalPitch > 0d && Math.Abs(hiddenGap - normalPitch) < 0.2d &&
                Math.Abs(visibleGap - 2d * normalPitch) < 0.2d,
                "Only the visible empty mark contributes an intervening line.");
            foreach (var page in new[] { hiddenHeading, visibleHeading })
            {
                var heading = FindWord(page, "GENERAL");
                var clause = FindWord(page, "Except");
                TestAssert.True(page.Any(ink => ink.Text.Trim() == "6." && Math.Abs(ink.Y - heading.Y) < 0.02d) &&
                    page.Any(ink => ink.Text.Trim() == "6.1" && Math.Abs(ink.Y - clause.Y) < 0.02d),
                    "The heading and clause keep their own list labels and physical baselines.");
            }

            HiddenMarkInk[] Render(bool hiddenMark) => RenderHiddenParagraphMarkProbe(mode,
                [
                    Paragraph("Text before the section."),
                    Paragraph("GENERAL EXCLUSIONS", (1, 0), hiddenMark, bold: true),
                    Paragraph("", hidden: true),
                    Paragraph("", (2, 1)),
                    Paragraph("", (3, 0), hidden: true),
                    Paragraph("", (3, 0), hidden: true),
                    Paragraph("Except as provided by law, the insurer may refuse the payment if the loss results from:", (3, 1)),
                    Paragraph("war, invasion or acts of foreign enemies;", (3, 2)),
                    Paragraph("Text after the section.")
                ],
                [
                    HiddenMarkAbstractList(0, [(6, "%1."), (1, "%1.%2."), (1, "%1.%2.%3.")]),
                    HiddenMarkAbstractList(1, [(6, "%1."), (1, "6.%2"), (1, "%1.%2.%3.")]),
                    HiddenMarkAbstractList(2, [(6, "%1."), (1, "6.%2"), (1, "6.1.%3")]),
                    HiddenMarkList(1, 0), HiddenMarkList(2, 1), HiddenMarkList(3, 2)
                ]);
        }

        static XElement Paragraph(string text, (int List, int Level)? numbering = null, bool? hidden = null, bool bold = false) =>
            HiddenMarkParagraph(text, numbering?.List, numbering?.Level ?? 0, hidden, "both", explicitIndent: true, bold: bold);
    }

    private readonly record struct HiddenMarkInk(string Text, double X, double Y);
    private static readonly OoxPdfDocxMarkupMode[] HiddenMarkProbeModes = [OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup];
    private static readonly XNamespace HiddenMarkWord = OoxNamespaces.WordprocessingNamespace;

    private static IEnumerable<string> NumberLabels(HiddenMarkInk[] ink, string[] knownLabels) =>
        ink.Select(show => show.Text.Trim()).Where(text => knownLabels.Contains(text, StringComparer.Ordinal));

    private static HiddenMarkInk FindWord(HiddenMarkInk[] ink, string word) =>
        ink.First(show => show.Text.Contains(word, StringComparison.Ordinal));

    private static HiddenMarkInk[] RenderHiddenParagraphMarkProbe(OoxPdfDocxMarkupMode mode, XElement[] paragraphs, XElement[] numbering)
    {
        var w = HiddenMarkWord;
        using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>",
                """<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>""",
                StringComparison.Ordinal),
            ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
            ["word/_rels/document.xml.rels"] = """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = new XElement(w + "document", new XElement(w + "body", paragraphs,
                new XElement(w + "sectPr",
                    new XElement(w + "pgSz", new XAttribute(w + "w", 11906), new XAttribute(w + "h", 16838)),
                    new XElement(w + "pgMar", new XAttribute(w + "top", 1134), new XAttribute(w + "right", 851),
                        new XAttribute(w + "bottom", 1134), new XAttribute(w + "left", 851),
                        new XAttribute(w + "header", 709), new XAttribute(w + "footer", 709), new XAttribute(w + "gutter", 0)))))
                .ToString(SaveOptions.DisableFormatting),
            ["word/numbering.xml"] = new XElement(w + "numbering", numbering).ToString(SaveOptions.DisableFormatting)
        });
        var document = DocxTests.ReadDocx(input, mode);
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
            mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
        PdfPage page = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
        return DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, includeTextTransforms: true)
            .Select(show => new HiddenMarkInk(show.Text, show.X, show.Y)).ToArray();
    }

    private static XElement HiddenMarkParagraph(string text, int? list = null, int level = 0,
        bool? hiddenMark = null, string? alignment = null, int after = 0, bool explicitIndent = false, bool bold = false)
    {
        var w = HiddenMarkWord;
        return new XElement(w + "p",
            new XElement(w + "pPr",
                list is int num ? new XElement(w + "numPr", new XElement(w + "ilvl", new XAttribute(w + "val", level)),
                    new XElement(w + "numId", new XAttribute(w + "val", num))) : null,
                new XElement(w + "spacing", new XAttribute(w + "after", after)),
                explicitIndent ? new XElement(w + "ind", new XAttribute(w + "left", 0), new XAttribute(w + "firstLine", 0)) : null,
                alignment is not null ? new XElement(w + "jc", new XAttribute(w + "val", alignment)) : null,
                new XElement(w + "rPr", Typeface(), hiddenMark is bool hidden
                    ? new XElement(w + "vanish", hidden ? null : new XAttribute(w + "val", 0)) : null)),
            text.Length == 0 ? null : new XElement(w + "r", new XElement(w + "rPr", Typeface(), bold ? new XElement(w + "b") : null),
                new XElement(w + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text)));

        XElement[] Typeface() =>
        [
            new(w + "rFonts", new XAttribute(w + "ascii", "Arial"), new XAttribute(w + "hAnsi", "Arial"), new XAttribute(w + "cs", "Arial")),
            new(w + "sz", new XAttribute(w + "val", 18))
        ];
    }

    private static XElement HiddenMarkAbstractList(int id, (int Start, string Format)[] levels, int left = 0, int hanging = 0)
    {
        var w = HiddenMarkWord;
        return new XElement(w + "abstractNum", new XAttribute(w + "abstractNumId", id),
            new XElement(w + "multiLevelType", new XAttribute(w + "val", levels.Length == 1 ? "hybridMultilevel" : "multilevel")),
            levels.Select((level, index) => new XElement(w + "lvl", new XAttribute(w + "ilvl", index),
                new XElement(w + "start", new XAttribute(w + "val", level.Start)),
                new XElement(w + "numFmt", new XAttribute(w + "val", "decimal")),
                new XElement(w + "lvlText", new XAttribute(w + "val", level.Format)),
                new XElement(w + "lvlJc", new XAttribute(w + "val", "left")),
                new XElement(w + "pPr", new XElement(w + "ind", new XAttribute(w + "left", left),
                    hanging == 0 ? new XAttribute(w + "firstLine", 0) : new XAttribute(w + "hanging", hanging))))));
    }

    private static XElement HiddenMarkList(int id, int abstractId, int? restart = null)
    {
        var w = HiddenMarkWord;
        return new XElement(w + "num", new XAttribute(w + "numId", id),
            new XElement(w + "abstractNumId", new XAttribute(w + "val", abstractId)),
            restart is int value ? new XElement(w + "lvlOverride", new XAttribute(w + "ilvl", 0),
                new XElement(w + "startOverride", new XAttribute(w + "val", value))) : null);
    }

    internal static void CheckNumberingMarkContent(IFontResolver? resolver)
    {
        string folder = Path.GetDirectoryName(NumberingMarkCase("numbering-marks.json"))!;
        using var manifest = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "numbering-marks.json")));
        using var golden = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "numbering-marks-office.json")));
        foreach (var row in manifest.RootElement.EnumerateArray())
        foreach (bool final in new[] { true, false })
        {
            string id = row.GetProperty("Id").GetString()!;
            string file = Path.GetFileName(row.GetProperty("Input").GetString()!);
            string path = Path.Combine(folder, file);
            TestAssert.Equal(row.GetProperty("Sha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))));
            string modeName = final ? "final-preserve" : "all-word-compatible";
            var expected = golden.RootElement.GetProperty("Rows").EnumerateArray()
                .Single(value => value.GetProperty("Id").GetString() == id && value.GetProperty("Mode").GetString() == modeName);
            var mode = final ? OoxPdfDocxMarkupMode.Final : OoxPdfDocxMarkupMode.AllMarkup;
            var document = DocxTests.ReadDocx(path, mode);
            var paragraphs = DocxBlockTraversal.EnumerateSourceParagraphs(document).Where(p => p.ListLabel is not null)
                .Distinct<DocxParagraph>(ReferenceEqualityComparer.Instance).ToArray();
            var first = paragraphs.Single(p => p.ListLabel!.Text == "1.");
            var owners = paragraphs.SelectMany(p => p.Runs).ToArray();
            TestAssert.True(first.ParagraphMarkRun is not null && DocxInlineContent.HasSupportedSourceOwner(first),
                "Parsed numbered marks own their shared paragraph source: " + id);
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = new DocxRenderer(resolver, mode, final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup).RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, includeTextTransforms: true).ToArray();
            foreach (string label in new[] { "1.", "2.", "3." })
                TestAssert.True(shows.Any(show => show.Text.Trim() == label && show.X >= 0d && show.X < page.Width && show.Y > 0d && show.Y < page.Height),
                    "A paragraph-mark insertion cannot discard its numbering content: " + id + "/" + modeName + "/" + label);
            if (resolver is null)
            {
                var firstPaint = shows.First(show => show.Text.Trim() == "1.");
                TestAssert.True(Math.Abs(firstPaint.X - expected.GetProperty("FirstMarkerX").GetDouble()) < 1d &&
                    Math.Abs(firstPaint.Y - expected.GetProperty("FirstMarkerY").GetDouble()) < 1d,
                    "Restored markers use the independent Word frame within the existing one-point tolerance: " + id);
            }
            var mathFonts = page.Fonts.Where(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal)).Select(font => font.Font).ToHashSet();
            var math = shows.Where(show => mathFonts.Contains(show.Font)).ToArray();
            bool hasMath = row.GetProperty("Kind").GetString() == "math";
            TestAssert.Equal(hasMath ? 18 : 0, math.Length);
            if (hasMath)
            {
                string text = string.Concat(math.Select(show => show.Text)).Normalize(NormalizationForm.FormKC);
                TestAssert.Equal(2, text.Split("x+2y", StringSplitOptions.None).Length - 1);
                TestAssert.Equal(2, text.Split("a+b=c", StringSplitOptions.None).Length - 1);
                string story = row.GetProperty("Story").GetString()!;
                string part = story is "body" or "cell" ? document.MainPartName : "/word/" + story + "1.xml";
                TestAssert.True(diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION" || d.PartName != part),
                    "An actual numbering mark cannot remove supported selected-story equations.");
                TestAssert.True(page.Images.Any(image => page.Content.Contains("/" + image.ResourceName + " Do", StringComparison.Ordinal)),
                    "Numbering-mark ownership preserves the adjacent picture.");
            }
            TestAssert.Contains("share the same input series.", DocxPageFootnoteNumberingTests.DecodeText(page));
            TestAssert.True(owners.Zip(paragraphs.SelectMany(p => p.Runs)).All(pair => ReferenceEquals(pair.First, pair.Second)),
                "Admitting the mark owner preserves the original text objects.");
        }
    }

    private static string NumberingMarkCase(string file) => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
        "..", "..", "..", "Cases", "CompositionProbes", file));
}
