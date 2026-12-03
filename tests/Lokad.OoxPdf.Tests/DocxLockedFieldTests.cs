using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Tests;

internal static class DocxLockedFieldTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public static void DocxLockedFieldsPreserveIndependentWordValuesAndUnlockedCounters() =>
        CheckWord("locked-page-fields.docx");

    public static void DocxLockedFieldsPreserveEmptyResultsAndIndependentNestedCounters() =>
        CheckWord("locked-page-field-edges.docx");

    public static void DocxEmptyLockedCountersKeepContinuousFootnotesOnTheirPages()
    {
        string input = Case(Path.Combine("..", "note-continuous-footnote.docx"));
        using var package = ZipFile.OpenRead(input);
        var parts = package.Entries.ToDictionary(entry => entry.FullName, entry =>
        {
            using var reader = new StreamReader(entry.Open());
            return reader.ReadToEnd();
        });
        const string mainPart = "word/document.xml";
        string original = parts[mainPart];

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry);
            var control = renderer.RenderPagesAsync(DocxTests.ReadDocx(input, mode), null, default)
                .ToBlockingEnumerable().ToArray();
            TestAssert.Equal(2, control.Length);
            for (int page = 0; page < control.Length; page++)
            {
                TestAssert.Equal(2, control[page].Annotations.Count);
                TestAssert.True(control[page].Annotations.All(link => link.Destination?.PageIndex == page),
                    "Each reference links to its own page's footnote.");
            }

            foreach (var (simple, closed, fieldLock, cached) in new (bool, bool, string?, string)[]
            {
                (true, true, "1", ""), (false, true, "1", ""),
                (true, true, "1", "99"), (true, true, null, ""), (false, false, "1", "")
            })
            {
                var field = Field("PAGE", cached, fieldLock, simple).ToArray();
                if (cached.Length == 0)
                {
                    if (simple) field[0].RemoveNodes();
                    else field = closed ? [.. field[..^2], field[^1]] : field[..^2];
                }

                var source = XDocument.Parse(original);
                source.Root!.Element(W + "body")!.Elements(W + "p").First().Add(field);
                parts[mainPart] = source.ToString();
                string edited = TestFixtures.WriteTempPackage(".docx", parts);
                try
                {
                    var document = DocxTests.ReadDocx(edited, mode);
                    bool emptyLocked = closed && fieldLock is not null && cached.Length == 0;
                    int certifiedEmpty = document.Paragraphs.SelectMany(paragraph => paragraph.FieldReferences)
                        .Count(reference => reference.HasEmptyLockedCounterResult);
                    TestAssert.Equal(emptyLocked ? 1 : 0, certifiedEmpty);
                    var pages = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
                    TestAssert.Equal(emptyLocked ? 2 : 1, pages.Length);
                    if (!emptyLocked) continue;

                    for (int page = 0; page < pages.Length; page++)
                    {
                        TestAssert.Equal(control[page].Content, pages[page].Content);
                        TestAssert.True(control[page].Annotations.SequenceEqual(pages[page].Annotations),
                            "An empty locked result preserves the placed footnote links.");
                    }
                }
                finally { File.Delete(edited); }
            }
        }
    }

    public static void DocxLockedFieldsUseBooleanLocksAndStoredFormatting()
    {
        foreach (string? value in new string?[] { null, "0", "false", "off", "1", "true", "on" })
        foreach (bool simple in new[] { true, false })
        foreach (string kind in new[] { "PAGE", "NUMPAGES" })
        {
            bool locked = value is "1" or "true" or "on";
            var paragraph = new XElement(W + "p", Field(kind, "99", value, simple, styled: true));
            var document = DocxTests.ReadDocx(Write([paragraph]), OoxPdfDocxMarkupMode.Final);
            var parsed = document.Paragraphs.Single();
            var run = parsed.Runs.Single();
            TestAssert.Equal(locked ? "99" : "{" + kind + "}", run.Text);
            TestAssert.Equal(locked ? 20d : 12d, run.FontSize);
            TestAssert.Equal(locked, run.Bold);
            TestAssert.Equal(!locked, parsed.FieldReferences.Single().UsesPlaceholder);
            TestAssert.Equal(locked, parsed.FieldReferences.Single().RendersCachedResult);
            TestAssert.True(parsed.FieldReferences.Single().HasCachedResult, "Stored values retain source metadata.");
            TestAssert.Equal(locked ? DocxCounterDependencies.None : kind == "PAGE"
                ? DocxCounterDependencies.PageNumber : DocxCounterDependencies.PageCount,
                DocxFieldText.GetDependencies(document.BodyElements));
        }
    }

    public static void DocxLockedFieldsSurviveCellsStaticStoriesAndCancellation()
    {
        var body = new XElement(W + "p", Run("Body: "), Field("PAGE", "99", "1", true));
        var cell = new XElement(W + "p", Run("Cell: "), Field("NUMPAGES", "88", "true", false));
        var table = new XElement(W + "tbl",
            new XElement(W + "tblPr", new XElement(W + "tblW", new XAttribute(W + "w", 3000), new XAttribute(W + "type", "dxa"))),
            new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", 3000))),
            new XElement(W + "tr", new XElement(W + "tc",
                new XElement(W + "tcPr", new XElement(W + "tcW", new XAttribute(W + "w", 3000), new XAttribute(W + "type", "dxa"))), cell)));
        var header = new XElement(W + "hdr", new XElement(W + "p", Run("Header: "), Field("PAGE", "66", "on", false)));
        var footer = new XElement(W + "ftr", new XElement(W + "p", Run("Footer: "), Field("NUMPAGES", "55", "1", true)));
        string input = Write([body, table], header, footer);
        var document = DocxTests.ReadDocx(input, OoxPdfDocxMarkupMode.Final);
        string text = RenderText(document, OoxPdfDocxMarkupMode.Final);
        foreach (string expected in new[] { "Body: 99", "Cell: 88", "Header: 66", "Footer: 55" })
            TestAssert.Contains(Compact(expected), Compact(text));
        TestAssert.Equal(DocxCounterDependencies.None, DocxFieldText.GetDependencies(document.BodyElements));
        TestAssert.True(document.HeaderParagraphs.Concat(document.FooterParagraphs)
            .SelectMany(paragraph => paragraph.FieldReferences).All(field => !field.UsesPlaceholder && field.RendersCachedResult),
            "Static stories retain their stored field values.");
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        using var source = File.OpenRead(input);
        using var output = new MemoryStream();
        TestAssert.Throws<OperationCanceledException>(() => OoxPdfConverter.Convert(source, output,
            new OoxPdfOptions { FontResolver = new PortableRenderingTests.PinnedResolver() }, cancellation.Token));
        TestAssert.Equal(0L, output.Length);
    }

    public static void DocxComplexCountersOwnStoredResultsAcrossAuthoredParagraphs()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (var (kind, fieldLock, computed) in new[] { ("PAGE", (string?)null, true), ("PAGE", "1", false), ("REF", null, false) })
        {
            XElement[] body = Paragraphs("Body", kind, fieldLock);
            XElement[] cell = Paragraphs("Cell", kind, fieldLock);
            string footerKind = kind == "PAGE" ? "NUMPAGES" : kind;
            var table = new XElement(W + "tbl", new XElement(W + "tblGrid",
                new XElement(W + "gridCol", new XAttribute(W + "w", 4200))),
                new XElement(W + "tr", new XElement(W + "tc", cell)));
            var footer = new XElement(W + "ftr", Paragraphs("Footer", footerKind, fieldLock));
            var document = DocxTests.ReadDocx(Write([.. body, table], footer: footer), mode);

            var bodyField = document.Paragraphs.SelectMany(paragraph => paragraph.FieldReferences).Single();
            var footerField = document.FooterParagraphs.SelectMany(paragraph => paragraph.FieldReferences).Single();
            foreach (var field in new[] { bodyField, footerField })
            {
                TestAssert.Equal(computed, field.UsesPlaceholder);
                TestAssert.Equal(!computed, field.RendersCachedResult);
                TestAssert.True(field.HasCachedResult, "The reference owns cached text from the later paragraphs.");
            }
            TestAssert.Equal(computed ? string.Empty : "Body old middle", string.Concat(document.Paragraphs[1].Runs.Select(run => run.Text)));

            string ink = Compact(RenderText(document, mode));
            foreach (string story in new[] { "Body", "Cell", "Footer" })
            {
                string middle = computed ? "1" : story + " old middle " + story + " old tail";
                TestAssert.Contains(Compact(story + " before " + middle + " " + story + " after"), ink);
            }
        }

        static XElement[] Paragraphs(string label, string kind, string? fieldLock)
        {
            XElement[] field = Field(kind, label + " old middle", fieldLock, simple: false).ToArray();
            return
            [
                new XElement(W + "p", Run(label + " before "), field[..^2]),
                new XElement(W + "p", field[^2]),
                new XElement(W + "p", Run(label + " old tail "), field[^1], Run(label + " after"))
            ];
        }
    }

    public static void DocxComplexCounterReferencesFollowDeletedParagraphMarks()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (bool fieldInSecondParagraph in new[] { false, true })
        {
            XElement[] field = Field("PAGE", "Stale continuation", locked: null, simple: false).ToArray();
            var start = new XElement(W + "p", Run("Counter: "), field[..^2]);
            var middle = new XElement(W + "p", field[^2]);
            var end = new XElement(W + "p", field[^1], Run("Complete."));
            XElement[] paragraphs = fieldInSecondParagraph
                ? [new XElement(W + "p", Run("Prefix "), Field("PAGE", "99", "1", simple: true)), start, middle, end]
                : [start, middle, end];
            paragraphs[0].AddFirst(new XElement(W + "pPr", new XElement(W + "rPr",
                new XElement(W + "del", new XAttribute(W + "id", "1"), new XAttribute(W + "author", "Reviewer")))));

            var document = DocxTests.ReadDocx(Write(paragraphs), mode);
            TestAssert.Equal(paragraphs.Length - (mode == OoxPdfDocxMarkupMode.Final ? 1 : 0), document.Paragraphs.Count);
            var owner = document.Paragraphs.Single(paragraph => paragraph.FieldReferences.Any(reference => reference.UsesPlaceholder));
            var reference = owner.FieldReferences.Single(reference => reference.UsesPlaceholder);
            TestAssert.True(reference.HasCachedResult && !reference.RendersCachedResult,
                "The placed reference must record the suppressed continuation after its paragraph merges.");
            TestAssert.Equal(DocxFieldKind.Page, owner.Runs[reference.TextRunIndex].FieldKind);
            string ink = Compact(RenderText(document, mode));
            if (fieldInSecondParagraph)
            {
                TestAssert.True(document.Paragraphs[0].FieldReferences.Single(field => !field.UsesPlaceholder).RendersCachedResult,
                    "The preceding locked reference must remain bound to its own cache.");
                TestAssert.Contains("Prefix99", ink);
            }
            TestAssert.Contains("Counter:1", ink);
            TestAssert.Contains("Complete.", ink);
            TestAssert.DoesNotContain("Stalecontinuation", ink);
        }
    }

    public static void DocxComplexCountersKeepCachedTextAtFlowBoundaries()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (string boundary in new[] { "body-table", "body-after-table", "adjacent-cells", "nested-table", "footer-table", "import" })
        {
            XElement[] field = Field("PAGE", "Stored instructions.", locked: null, simple: false).ToArray();
            var start = new XElement(W + "p", Run("Before "), field[..^1]);
            var end = new XElement(W + "p", field[^1], Run("After boundary."));
            var intervening = new XElement(W + "p", Run("Independent cell content."));
            XElement? footer = boundary == "footer-table" ? new XElement(W + "ftr", start, Table(Cell(end))) : null;
            XElement[] body = boundary switch
            {
                "body-table" => [start, Table(Cell(end))],
                "body-after-table" => [start, Table(Cell(intervening)), end],
                "adjacent-cells" => [Table(Cell(start), Cell(end))],
                "nested-table" => [Table(Cell(start, Table(Cell(intervening)), end))],
                "import" => [start, new XElement(W + "altChunk"), end],
                _ => [new XElement(W + "p", Run("Body control."))]
            };

            using var stream = File.OpenRead(Write(body, footer: footer));
            var diagnostics = new List<OoxPdfDiagnostic>();
            var document = new DocxReader().Read(OoxPackage.Open(stream, default), diagnostics.Add, default, mode);
            string ink = Compact(RenderText(document, mode));
            TestAssert.Contains("BeforeStoredinstructions.", ink);
            TestAssert.Contains("Afterboundary.", ink);
            TestAssert.DoesNotContain("Before1", ink);
            if (boundary is "body-after-table" or "nested-table")
                TestAssert.Contains("Independentcellcontent.", ink);
            var warning = diagnostics.Single(d => d.Id == "DOCX_UNSUPPORTED_COMPLEX_FIELD");
            TestAssert.Equal(footer is null ? "/word/document.xml" : "/word/footer.xml", warning.PartName);
        }

        static XElement Cell(params XElement[] blocks) => new(W + "tc", blocks);
        static XElement Table(params XElement[] cells) => new(W + "tbl",
            new XElement(W + "tblGrid", cells.Select(_ => new XElement(W + "gridCol", new XAttribute(W + "w", 4000)))),
            new XElement(W + "tr", cells));
    }

    private static void CheckWord(string file)
    {
        using var gold = JsonDocument.Parse(File.ReadAllText(Case("locked-page-fields-office.json")));
        var row = gold.RootElement.GetProperty("Controls").EnumerateArray().Single(row => row.GetProperty("Input").GetString() == file);
        TestAssert.Equal(row.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(Case(file)))));
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var document = DocxTests.ReadDocx(Case(file), mode);
            TestAssert.Equal(Compact(row.GetProperty("WordText").GetString()!), Compact(RenderText(document, mode)));
        }
    }

    private static string RenderText(DocxDocument document, OoxPdfDocxMarkupMode mode)
    {
        var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
            : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
        var pages = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry).RenderPagesAsync(document, null, default).ToBlockingEnumerable();
        return string.Join(" ", pages.SelectMany(page => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)).Select(show => show.Text));
    }

    private static string Compact(string text) => string.Concat(text.Where(character => !char.IsWhiteSpace(character)));
    private static string Case(string file) => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "CompositionProbes", file));
    private static XElement Run(string text) => new(W + "r", new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text));

    private static IEnumerable<XElement> Field(string kind, string cached, string? locked, bool simple, bool styled = false)
    {
        var result = Run(cached);
        if (styled) result.AddFirst(new XElement(W + "rPr", new XElement(W + "b"), new XElement(W + "sz", new XAttribute(W + "val", 40))));
        if (simple)
        {
            yield return new XElement(W + "fldSimple", new XAttribute(W + "instr", " " + kind + " "),
                locked is null ? null : new XAttribute(W + "fldLock", locked), result);
            yield break;
        }
        yield return new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "begin"),
            locked is null ? null : new XAttribute(W + "fldLock", locked)));
        foreach (string part in new[] { " " + kind[..2], kind[2..] + " " })
            yield return new XElement(W + "r", new XElement(W + "instrText", new XAttribute(XNamespace.Xml + "space", "preserve"), part));
        yield return new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "separate")));
        yield return result;
        yield return new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end")));
    }

    private static string Write(XElement[] elements, XElement? header = null, XElement? footer = null)
    {
        using var archive = ZipFile.OpenRead(Case("locked-page-fields.docx"));
        var parts = archive.Entries.ToDictionary(entry => entry.FullName, entry =>
        {
            using var reader = new StreamReader(entry.Open());
            return reader.ReadToEnd();
        });
        var doc = XDocument.Parse(parts["word/document.xml"]);
        var body = doc.Root!.Element(W + "body")!;
        var section = new XElement(body.Element(W + "sectPr")!);
        body.ReplaceNodes(elements, section);
        var relationships = XDocument.Parse(parts["word/_rels/document.xml.rels"]);
        var types = XDocument.Parse(parts["[Content_Types].xml"]);
        foreach (var (name, story) in new[] { ("header", header), ("footer", footer) })
        {
            if (story is null) continue;
            parts["word/" + name + ".xml"] = story.ToString();
            section.AddFirst(new XElement(W + (name + "Reference"), new XAttribute(W + "type", "default"), new XAttribute(R + "id", name)));
            relationships.Root!.Add(new XElement(relationships.Root.Name.Namespace + "Relationship",
                new XAttribute("Id", name), new XAttribute("Type", R.NamespaceName + "/" + name), new XAttribute("Target", name + ".xml")));
            types.Root!.Add(new XElement(types.Root.Name.Namespace + "Override", new XAttribute("PartName", "/word/" + name + ".xml"),
                new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml." + name + "+xml")));
        }
        parts["word/document.xml"] = doc.ToString();
        parts["word/_rels/document.xml.rels"] = relationships.ToString();
        parts["[Content_Types].xml"] = types.ToString();
        return TestFixtures.WriteTempPackage(".docx", parts);
    }
}
