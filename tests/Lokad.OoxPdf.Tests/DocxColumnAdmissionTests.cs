using System.IO.Compression;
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

internal static partial class DocxColumnAdmissionTests
{
    public static void DocxColumnAdmissionMatchesIndependentWordOrigins()
    {
        if (!OperatingSystem.IsWindows() || !File.Exists(Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "calibri.ttf")))
            TestAssert.Skip("Independent column origins require installed Windows fonts.");
        using var gold = Gold();
        foreach (var row in gold.RootElement.GetProperty("Rows").EnumerateArray())
        {
            bool review = row.GetProperty("Mode").GetString() != "final-preserve";
            var pages = Renderer(review).RenderPagesAsync(Read(row.GetProperty("Input").GetString()!, review), null, default)
                .ToBlockingEnumerable().ToArray();
            TestAssert.Equal(row.GetProperty("Pages").GetInt32(), pages.Length);
            var chars = Characters(pages);
            TestAssert.Equal(row.GetProperty("ExpectedBodyText").GetString(), new string(chars.Select(c => c.Character).ToArray()));
            var anchors = row.GetProperty("Anchors");
            TestAssert.True(anchors.GetArrayLength() > 0, "Native X coverage requires real anchors.");
            foreach (var anchor in anchors.EnumerateArray())
            {
                var actual = chars[anchor.GetProperty("Offset").GetInt32()];
                TestAssert.True(actual.Character.ToString() == anchor.GetProperty("Character").GetString() &&
                    actual.Page == anchor.GetProperty("Page").GetInt32() &&
                    Math.Abs(actual.X - anchor.GetProperty("X").GetDouble()) <= 1d &&
                    Math.Abs(actual.Y - anchor.GetProperty("Y").GetDouble()) <= 1d &&
                    Math.Abs(actual.Size - anchor.GetProperty("Size").GetDouble()) <= .1d,
                    $"Admitted column origins match Word: {row.GetProperty("Id").GetString()}/{actual}.");
            }
        }
    }

    public static void DocxColumnAdmissionKeepsNaturallyFittingTextBeforeAdvancing()
    {
        const string target = "Target gyp";
        const string continuation = "Continuation gyp";
        foreach (bool review in new[] { false, true })
        {
            var renderer = Renderer(review, new PortableRenderingTests.PinnedResolver());
            var roomy = Render(600).Single();
            var clear = Render(850).Single();
            var crossing = Render(940).Single();
            var roomyTarget = PortableRenderingTests.ReadPaintedSourceLabel(roomy, target);
            double inkBottom = roomyTarget.Min(glyph => glyph.Ink.Y);
            TestAssert.True(inkBottom > 42.5d && inkBottom < 47d,
                "The two authored column boundaries straddle the target's painted ink.");
            TestAssert.True(roomyTarget.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(clear, target)),
                "Unused leading can fall below the frame without moving a fitting line.");
            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(clear, continuation).Min(glyph => glyph.Ink.X) > 150d,
                "The full advance still carries the following line to the next column.");
            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(crossing, target).Min(glyph => glyph.Ink.X) > 150d,
                "When the target's natural box or ink crosses the boundary, it moves intact.");

            PdfPage[] Render(int bottomMargin)
            {
                using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/document.xml"] = $$"""
                        <w:document xmlns:w="{{Word}}"><w:body>
                          <w:p><w:pPr><w:spacing w:before="0" w:after="4000" w:line="240" w:lineRule="exact"/></w:pPr>
                            <w:r><w:t>Preceding body</w:t></w:r>
                          </w:p>
                          <w:p><w:pPr><w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="auto"/></w:pPr>
                            <w:r><w:rPr><w:rFonts w:ascii="DejaVu Sans" w:hAnsi="DejaVu Sans"/><w:sz w:val="24"/></w:rPr>
                              <w:t>{{target}}</w:t><w:br/><w:t>{{continuation}}</w:t><w:br/><w:t>Closing body</w:t>
                            </w:r>
                          </w:p>
                          <w:sectPr><w:pgSz w:w="6000" w:h="6000"/>
                            <w:pgMar w:top="600" w:bottom="{{bottomMargin}}" w:left="600" w:right="600"/>
                            <w:cols w:num="2" w:space="360"/>
                          </w:sectPr>
                        </w:body></w:document>
                        """
                });
                var mode = review ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final;
                return renderer.RenderPagesAsync(DocxTests.ReadDocx(input, mode), null, default).ToBlockingEnumerable().ToArray();
            }
        }
    }

    public static void DocxColumnAdmissionTreatsFalseAndOffAsUnequalWidths()
    {
        const string input = "wide-narrow-pages.docx";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (bool review in new[] { false, true })
        {
            var renderer = Renderer(review, resolver);
            var source = Read(input, review);
            TestAssert.Equal("0", source.FinalSectionBreak!.ColumnEqualWidthValue);
            var unequal = Render(source);
            var equal = Render(ReadWidth("true"));
            TestAssert.True(!Characters(unequal).SequenceEqual(Characters(equal)),
                "The unequal and equal column controls must position their text differently.");

            foreach (string value in new[] { "false", "off" })
                AssertSamePaint(unequal, Render(ReadWidth(value)), value);
            foreach (string? value in new[] { null, "future" })
                AssertSamePaint(equal, Render(ReadWidth(value)), value);

            DocxDocument ReadWidth(string? value)
            {
                var edited = Read(input, review, xml => xml.Descendants(Word + "cols").Single()
                    .SetAttributeValue(Word + "equalWidth", value));
                TestAssert.Equal(value, edited.FinalSectionBreak!.ColumnEqualWidthValue);
                return edited;
            }

            PdfPage[] Render(DocxDocument document) => renderer.RenderPagesAsync(document, null, default)
                .ToBlockingEnumerable().ToArray();
        }

        static void AssertSamePaint(PdfPage[] expected, PdfPage[] actual, string? value)
        {
            TestAssert.True(expected.Select(page => page.Content).SequenceEqual(actual.Select(page => page.Content)),
                $"Column equalWidth={value ?? "(omitted)"} keeps the expected page count and paint.");
        }
    }

    public static void DocxColumnAdmissionUsesExplicitUnequalColumnCount()
    {
        const string input = "wide-narrow-pages.docx";
        const string warning = "DOCX_UNSUPPORTED_MULTI_COLUMN";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (bool review in new[] { false, true })
        {
            var renderer = Renderer(review, resolver);
            var explicitColumns = Render("2", unequal: true);
            TestAssert.True(explicitColumns.Diagnostics.Any(diagnostic => diagnostic.Id == warning),
                "The unequal column control reports the existing sequential-flow fallback.");
            foreach (string? count in new[] { null, "1" })
            {
                var actual = Render(count, unequal: true);
                TestAssert.True(explicitColumns.Pages.Select(page => page.Content)
                    .SequenceEqual(actual.Pages.Select(page => page.Content)),
                    "Explicit column definitions keep their text, positions and page ownership.");
                TestAssert.True(explicitColumns.Diagnostics.SequenceEqual(actual.Diagnostics),
                    "Changing the ignored count keeps the same column-flow diagnostics.");
            }

            var equalColumns = Render("2", unequal: false);
            var singleColumn = Render("1", unequal: false);
            TestAssert.True(equalColumns.Diagnostics.Any(diagnostic => diagnostic.Id == warning) &&
                singleColumn.Diagnostics.All(diagnostic => diagnostic.Id != warning),
                "Equal-width sections still use the authored count for diagnostic admission.");
            TestAssert.True(!Characters(equalColumns.Pages).SequenceEqual(Characters(singleColumn.Pages)),
                "Equal-width sections still use the authored count for layout.");

            var oneDefinition = Render("1", unequal: true, columns => columns.Elements(Word + "col").Last().Remove());
            TestAssert.True(oneDefinition.Diagnostics.All(diagnostic => diagnostic.Id != warning) &&
                !Characters(oneDefinition.Pages).SequenceEqual(Characters(singleColumn.Pages)),
                "A single explicit width retains its authored frame without a multi-column warning.");
            var noDefinitions = Render("1", unequal: true, columns => columns.Elements(Word + "col").Remove());
            TestAssert.True(singleColumn.Pages.Select(page => page.Content)
                .SequenceEqual(noDefinitions.Pages.Select(page => page.Content)),
                "Missing explicit definitions retain the full-width single-column fallback.");

            (PdfPage[] Pages, List<OoxPdfDiagnostic> Diagnostics) Render(string? count, bool unequal,
                Action<XElement>? configureColumns = null)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var source = Read(input, review, xml =>
                {
                    XElement columns = xml.Descendants(Word + "cols").Single();
                    columns.SetAttributeValue(Word + "equalWidth", unequal ? "false" : "true");
                    columns.SetAttributeValue(Word + "num", count);
                    configureColumns?.Invoke(columns);
                }, diagnostics.Add);
                TestAssert.Equal(count, source.FinalSectionBreak!.ColumnCountValue);
                var pages = renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
                return (pages, diagnostics);
            }
        }
    }

    public static void DocxColumnAdmissionSharesLocalPlacementAcrossSpacingAndAlignment()
    {
        foreach (string rule in new[] { "atLeast", "exact", "auto" })
        foreach (string alignment in new[] { "left", "center", "right", "both" })
        foreach (bool indent in new[] { false, true })
        {
            void Properties(XDocument xml)
            {
                foreach (var p in Paragraphs(xml))
                {
                    var properties = p.Element(Word + "pPr")!;
                    properties.Add(new XElement(Word + "jc", new XAttribute(Word + "val", alignment)));
                    if (indent) properties.Add(new XElement(Word + "ind", new XAttribute(Word + "left", "240"), new XAttribute(Word + "firstLine", "120")));
                    var spacing = properties.Element(Word + "spacing")!;
                    spacing.SetAttributeValue(Word + "lineRule", rule);
                    spacing.SetAttributeValue(Word + "line", rule == "auto" ? "240" : "560");
                }
            }
            var source = Read("two-pages.docx", modify: Properties);
            var single = Read("two-pages.docx", modify: xml =>
            {
                Properties(xml);
                var section = xml.Descendants(Word + "sectPr").Single();
                section.Element(Word + "pgSz")!.SetAttributeValue(Word + "w", "7200");
                section.Element(Word + "cols")!.SetAttributeValue(Word + "num", "1");
            });
            var layout = Layout(source); var singleLayout = Layout(single);
            var admitted = FrameLines(layout).ToArray(); var control = FrameLines(singleLayout).ToArray();
            TestAssert.Equal(control.Length, admitted.Length);
            TestAssert.True(admitted.Any(line => line.Column > 0), "The control must actually cross a column boundary.");
            foreach (var pair in admitted.Zip(control))
            {
                TestAssert.Equal(pair.Second.Line.Text, pair.First.Line.Text);
                TestAssert.Equal(pair.Second.Line.SourceBlockIndex, pair.First.Line.SourceBlockIndex);
                TestAssert.Equal(pair.Second.Line.SourceLineIndex, pair.First.Line.SourceLineIndex);
                TestAssert.Equal(pair.Second.Line.Width, pair.First.Line.Width);
                TestAssert.True(Math.Abs(pair.First.Line.X - pair.First.FrameX - pair.Second.Line.X + pair.Second.FrameX) < .00001d,
                    "Identical column constraints retain the same local line placement after admission.");
            }
        }
    }

    public static void DocxColumnAdmissionKeepsRunSplitsAndNavigation()
    {
        foreach (string input in new[] { "two-pages.docx", "wide-narrow-pages.docx", "narrow-wide-pages.docx" })
        foreach (bool review in new[] { false, true })
        {
            var source = Read(input, review);
            var original = Renderer(review, new PortableRenderingTests.PinnedResolver()).RenderPagesAsync(source, null, default)
                .ToBlockingEnumerable().ToArray();
            var originalCharacters = Characters(original).Select(c => (c.Character, c.Page, c.Y, c.Size)).ToArray();
            var beforeLines = FrameLines(Layout(source)).ToArray();
            foreach (bool navigation in new[] { false, true })
            {
                var changed = Read(input, review, xml =>
                {
                    var paragraphs = Paragraphs(xml); var target = paragraphs[4];
                    var run = target.Elements(Word + "r").First(); string text = run.Element(Word + "t")!.Value;
                    int split = text.IndexOf(' ') + 1;
                    var first = new XElement(run); first.Element(Word + "t")!.Value = text[..split];
                    var second = new XElement(run); second.Element(Word + "t")!.Value = text[split..];
                    first.Element(Word + "t")!.SetAttributeValue(XNamespace.Xml + "space", "preserve");
                    second.Element(Word + "t")!.SetAttributeValue(XNamespace.Xml + "space", "preserve");
                    run.ReplaceWith(first, second);
                    if (!navigation) return;
                    target.Element(Word + "pPr")!.AddAfterSelf(new XElement(Word + "bookmarkStart",
                        new XAttribute(Word + "id", "7"), new XAttribute(Word + "name", "ColumnTarget")));
                    target.Add(new XElement(Word + "bookmarkEnd", new XAttribute(Word + "id", "7")));
                    foreach (var p in new[] { paragraphs[0], target })
                    {
                        var runs = p.Elements(Word + "r").ToArray(); foreach (var item in runs) item.Remove();
                        var link = new XElement(Word + "hyperlink", new XAttribute(Word + "anchor", "ColumnTarget"), runs);
                        if (p.Element(Word + "bookmarkEnd") is { } end) end.AddBeforeSelf(link);
                        else p.Add(link);
                    }
                });
                var pages = Renderer(review, new PortableRenderingTests.PinnedResolver()).RenderPagesAsync(changed, null, default)
                    .ToBlockingEnumerable().ToArray();
                TestAssert.Equal(original.Length, pages.Length);
                // Text-show chunks can split at source-run boundaries. Their
                // starts do not describe the X of every decoded character.
                TestAssert.True(originalCharacters
                    .SequenceEqual(Characters(pages).Select(c => (c.Character, c.Page, c.Y, c.Size))),
                    "Source-preserving transformations retain text, pages, baselines and sizes.");
                var afterLines = FrameLines(Layout(changed)).ToArray();
                TestAssert.Equal(beforeLines.Length, afterLines.Length);
                foreach (var pair in beforeLines.Zip(afterLines))
                    TestAssert.True(pair.First.Line.Text == pair.Second.Line.Text && pair.First.Page == pair.Second.Page &&
                        Math.Abs(pair.First.Line.X - pair.Second.Line.X) < .00001d &&
                        Math.Abs(pair.First.Line.BaselineY - pair.Second.Line.BaselineY) < .00001d &&
                        Math.Abs(pair.First.Line.Width - pair.Second.Line.Width) < .00001d,
                        "Run splitting and navigation preserve measured line geometry.");
                if (!navigation) continue;
                var target = afterLines.First(line => line.Line.SourceBlockIndex == 4 && line.Line.SourceLineIndex == 0);
                var destinations = pages.SelectMany(page => page.Annotations).Where(a => a.Destination is not null).ToArray();
                TestAssert.True(destinations.Length > 1, "Both the source jump and wrapped target link remain clickable.");
                foreach (var annotation in destinations)
                {
                    TestAssert.Equal(target.Page, annotation.Destination!.Value.PageIndex);
                    TestAssert.True(Math.Abs(annotation.Destination.Value.Left!.Value - target.FrameX + 3d) < .00001d,
                        "The bookmark viewport uses the admitted column frame.");
                }
            }
        }
    }

    public static void DocxColumnWidthsRetainHardBreaksTabsAndPageCounters()
    {
        foreach (string input in new[] { "wide-narrow-pages.docx", "narrow-wide-pages.docx" })
        foreach (bool review in new[] { false, true })
        {
            using var gold = Gold();
            string expected = gold.RootElement.GetProperty("Rows").EnumerateArray()
                .First(row => row.GetProperty("Input").GetString() == input).GetProperty("ExpectedBodyText").GetString()!;
            var document = Read(input, review, xml =>
            {
                var paragraphs = Paragraphs(xml);
                var run = paragraphs[4].Elements(Word + "r").First(); var text = run.Element(Word + "t")!;
                string value = text.Value; int split = value.IndexOf("careful", StringComparison.Ordinal);
                TestAssert.True(split > 0, "The break transformation must address real source text.");
                text.Value = value[..split];
                text.AddAfterSelf(new XElement(Word + "br"), new XElement(Word + "br"), new XElement(Word + "tab"),
                    new XElement(Word + "t", value[split..]));
                var properties = paragraphs[^1].Element(Word + "pPr")!;
                var runProperties = paragraphs[^1].Elements(Word + "r").First().Element(Word + "rPr")!;
                XElement Literal(string value) => new(Word + "r", new XElement(runProperties), new XElement(Word + "t", value));
                var counter = new XElement(Word + "p", new XElement(properties), Literal("Counter"),
                    new XElement(Word + "fldSimple", new XAttribute(Word + "instr", "PAGE"), Literal("1")), Literal("/"),
                    new XElement(Word + "fldSimple", new XAttribute(Word + "instr", "NUMPAGES"), Literal("1")), Literal("."));
                xml.Descendants(Word + "sectPr").Single().AddBeforeSelf(counter);
            });
            var pages = Renderer(review, new PortableRenderingTests.PinnedResolver()).RenderPagesAsync(document, null, default)
                .ToBlockingEnumerable().ToArray();
            TestAssert.True(pages.Length > 1, "The counter control must cross a physical page.");
            string text = new(Characters(pages).Select(c => c.Character).ToArray());
            TestAssert.True(text.StartsWith(expected, StringComparison.Ordinal) &&
                text.EndsWith($"Counter{pages.Length}/{pages.Length}.", StringComparison.Ordinal),
                "Width changes retain explicit breaks, source content and counters on the final physical page.");
        }
    }

    private static IEnumerable<(DocxTextLineLayout Line, int Page, int Column, double FrameX)> FrameLines(DocxLayout layout)
    {
        for (int pi = 0; pi < layout.Pages.Count; pi++)
        {
            var page = layout.Pages[pi]; int column = 0; double previous = double.PositiveInfinity;
            foreach (var line in page.Items.OfType<DocxTextLineLayout>())
            {
                if (line.BaselineY > previous + .001d) column++;
                TestAssert.True(column < page.ColumnFrames.Count, "Only the authored physical columns are admitted.");
                yield return (line, pi, column, page.ColumnFrames[column].X);
                previous = line.BaselineY;
            }
        }
    }

    private static (char Character, int Page, double X, double Y, double Size)[] Characters(PdfPage[] pages) =>
        pages.SelectMany((page, pi) => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true)
            .SelectMany(show => Compact(show.Text).Select(c => (c, pi, show.X, show.Y, show.Size)))).ToArray();
    private static string Compact(string text) => new(text.Normalize(NormalizationForm.FormKC).Where(c => !char.IsWhiteSpace(c)).ToArray());
    private static DocxLayout Layout(DocxDocument document)
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        var measurer = DocxFontPlanTextMeasurer.CreateAsync(DocxFontPlan.Create(document, resolver, default),
            resolver.Resolve(new FontRequest("Calibri", false, false)), default, resolver).GetAwaiter().GetResult();
        return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, measurer, default);
    }
    private static DocxRenderer Renderer(bool review, IFontResolver? resolver = null) => new(resolver,
        review ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final,
        review ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
    private static readonly XNamespace Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static XElement[] Paragraphs(XDocument xml) => xml.Root!.Element(Word + "body")!.Elements(Word + "p").ToArray();
    private static string Cases => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "ColumnAdmission"));
    private static JsonDocument Gold() => JsonDocument.Parse(File.ReadAllText(Path.Combine(Cases, "office.json")));
    private static DocxDocument Read(string name, bool review = false, Action<XDocument>? modify = null,
        Action<OoxPdfDiagnostic>? diagnosticSink = null)
    {
        string input = Path.Combine(Cases, name);
        using var gold = Gold();
        string hash = gold.RootElement.GetProperty("Rows").EnumerateArray().First(r => r.GetProperty("Input").GetString() == name)
            .GetProperty("InputSha256").GetString()!;
        TestAssert.Equal(hash, Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
        if (modify is null) return ReadPackage(input);
        var parts = new Dictionary<string, string>();
        using (var zip = ZipFile.OpenRead(input))
            foreach (var entry in zip.Entries) { using var reader = new StreamReader(entry.Open()); parts[entry.FullName] = reader.ReadToEnd(); }
        var document = XDocument.Parse(parts["word/document.xml"]); modify(document); parts["word/document.xml"] = document.ToString();
        string temporary = TestFixtures.WriteTempPackage(".docx", parts);
        try { return ReadPackage(temporary); }
        finally { File.Delete(temporary); }

        DocxDocument ReadPackage(string path)
        {
            using var stream = File.OpenRead(path);
            using var package = OoxPackage.Open(stream, default);
            var mode = review ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final;
            return new DocxReader().Read(package, diagnosticSink, default, mode);
        }
    }
}
