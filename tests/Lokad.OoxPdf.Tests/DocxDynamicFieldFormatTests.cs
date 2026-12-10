using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;

namespace Lokad.OoxPdf.Tests;

internal static class DocxDynamicFieldFormatTests
{
    private static readonly string[] GoldFiles = ["minimum-passive-page-fields-office.json",
        "minimum-field-code-office.json", "minimum-field-mark-office.json", "minimum-field-format-office.json"];

    public static void DocxDynamicFieldFormatUsesSourceOwnersAcrossSimpleComplexAndPreservedResults()
    {
        foreach (string file in GoldFiles)
        {
            using var gold = JsonDocument.Parse(File.ReadAllText(Case(file)));
            foreach (var row in gold.RootElement.GetProperty("Rows").EnumerateArray())
            {
                var document = DocxTests.ReadDocx(Case(row.GetProperty("Id").GetString() + ".docx"),
                    row.GetProperty("Mode").GetString() == "final-preserve" ? OoxPdfDocxMarkupMode.Final : OoxPdfDocxMarkupMode.AllMarkup);
                var paragraph = document.HeaderParagraphs.Concat(document.FooterParagraphs).Single();
                var run = paragraph.Runs.Single(run => run.FieldKind is DocxFieldKind.Page or DocxFieldKind.NumPages);
                double expected = row.GetProperty("WordFieldGlyphs")[0].GetProperty("Size").GetDouble();
                TestAssert.True(Math.Abs(run.FontSize - expected) < .1d,
                    "Computed fields use instruction formatting; explicit MERGEFORMAT retains cached result formatting.");
                var field = paragraph.FieldReferences.Single();
                TestAssert.True(field.UsesPlaceholder && !field.RendersCachedResult && field.HasCachedResult,
                    "Formatting ownership does not replace dynamic field identity with stale result text.");
            }
        }
        foreach (string kind in new[] { "header", "footer" })
        {
            var document = DocxTests.ReadDocx(Case("math-page-fields-simple-" + kind + ".docx"), OoxPdfDocxMarkupMode.Final);
            var runs = document.HeaderParagraphs.Concat(document.FooterParagraphs).SelectMany(paragraph => paragraph.Runs)
                .Where(run => run.FieldKind is DocxFieldKind.Page or DocxFieldKind.NumPages).ToArray();
            TestAssert.Equal(2, runs.Length);
            TestAssert.True(runs.All(run => run.FontFamily == "Calibri" && run.FontSize == 12d),
                "The independent math/story controls inherit instruction Calibri instead of cached Arial.");
        }
    }

    public static void DocxDynamicFieldFormatMatchesIndependentWordGlyphOriginsAndSizes()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent field origins require installed Windows fonts.");
        CheckGlyphs(null, compareWord: true);
    }

    public static void DocxLegacyPageNumberBlockKeepsInlineOrderAndDecimalFormat()
    {
        const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>",
                    """<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>""",
                    StringComparison.Ordinal),
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/_rels/document.xml.rels"] = $$"""
                    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="rIdFooter" Type="{{r}}/footer" Target="footer1.xml"/>
                    </Relationships>
                    """,
                ["word/document.xml"] = $$"""
                    <w:document xmlns:w="{{w}}" xmlns:r="{{r}}"><w:body>
                      <w:p><w:r><w:t>First</w:t></w:r></w:p>
                      <w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Second</w:t></w:r></w:p>
                      <w:sectPr><w:footerReference w:type="default" r:id="rIdFooter"/>
                        <w:pgNumType w:start="7" w:fmt="upperRoman"/>
                      </w:sectPr>
                    </w:body></w:document>
                    """,
                ["word/footer1.xml"] = $$"""
                    <w:ftr xmlns:w="{{w}}"><w:p>
                      <w:r><w:t xml:space="preserve">Number </w:t><w:pgNum/><w:t xml:space="preserve"> / </w:t></w:r>
                      <w:fldSimple w:instr="PAGE"><w:r><w:t>stale</w:t></w:r></w:fldSimple>
                    </w:p></w:ftr>
                    """
            });
            var doc = DocxTests.ReadDocx(input, mode);
            var footer = doc.FooterParagraphs.Single();
            var legacy = footer.FieldReferences.Single(field => field.SourceKind == DocxFieldSourceKind.PageNumberBlock);
            TestAssert.Equal(DocxCounterFormat.Decimal, footer.Runs[legacy.TextRunIndex].CounterFormat);
            TestAssert.True(legacy.UsesPlaceholder && !legacy.HasCachedResult,
                "The run child carries the source position of an evaluated page counter.");
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var pages = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry)
                .RenderPagesAsync(doc, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(2, pages.Length);
            TestAssert.Contains("Number 7 / VII", string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(pages[0]).Select(show => show.Text)));
            TestAssert.Contains("Number 8 / VIII", string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(pages[1]).Select(show => show.Text)));
        }
    }

    public static void DocxDynamicFieldRomanSwitchesUpdateFooterTableCounters()
    {
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var source = DocxInlineCompositionTests.ReadMutation("Composition/composed-inline-frame-total-count", mode,
            bookmark: false, split: false, (xml, w, _) =>
            {
                foreach (var field in xml.Descendants(w + "fldSimple"))
                {
                    string? opcode = (string?)field.Attribute(w + "instr");
                    if (opcode is not ("PAGE" or "NUMPAGES")) continue;
                    field.SetAttributeValue(w + "instr", opcode == "PAGE"
                        ? "PAGE \\* \"roman\" \\* MERGEFORMAT" : "NUMPAGES \\* \"MERGEFORMAT\" \\* \"ROMAN\"");
                    field.Descendants(w + "t").Single().Value = "stale";
                }
            }, partOverride: "word/footer1.xml");
        var diagnostics = new List<OoxPdfDiagnostic>();
        var pages = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
        string[] numerals = ["", "I", "II", "III", "IV", "V"];
        TestAssert.True(pages.Length >= 3 && pages.Length < numerals.Length,
            "The composed report retains its multipage footer table and exercises a finalized total distinct from the first page.");
        for (int i = 0; i < pages.Length; i++)
        {
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(pages[i], usePageCoordinates: true).ToArray();
            var footer = shows.Single(show => show.Text.StartsWith("Footer:", StringComparison.Ordinal));
            string line = string.Concat(shows.Where(show => Math.Abs(show.Y - footer.Y) < .01d)
                .OrderBy(show => show.X).Select(show => show.Text));
            TestAssert.Contains("Page " + numerals[i + 1].ToLowerInvariant() + " of " + numerals[pages.Length], line);
            string math = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(pages[i], usePageCoordinates: true,
                honorActualText: false, fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal))
                .Where(show => Math.Abs(show.Y - footer.Y) < 14d).Select(show => show.Text)).Normalize(NormalizationForm.FormKC);
            TestAssert.Equal("ratetimeratetime", math);
            TestAssert.True(!line.Contains("stale", StringComparison.Ordinal), "The visible field ignores its obsolete cached value.");
        }
        TestAssert.True(diagnostics.All(item => item.Id != "DOCX_UNSUPPORTED_EQUATION" || item.PartName != "/word/footer1.xml"),
            "Both native fractions remain supported around the computed fields.");
    }

    internal static void CheckGlyphs(IFontResolver? resolver, bool compareWord)
    {
        foreach (string file in GoldFiles)
        {
            using var gold = JsonDocument.Parse(File.ReadAllText(Case(file)));
            foreach (var row in gold.RootElement.GetProperty("Rows").EnumerateArray())
            {
                string input = Case(row.GetProperty("Id").GetString() + ".docx");
                TestAssert.Equal(row.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
                bool final = row.GetProperty("Mode").GetString() == "final-preserve";
                var mode = final ? OoxPdfDocxMarkupMode.Final : OoxPdfDocxMarkupMode.AllMarkup;
                var geometry = final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
                var pages = new DocxRenderer(resolver, mode, geometry).RenderPagesAsync(DocxTests.ReadDocx(input, mode), null, default).ToBlockingEnumerable().ToArray();
                foreach (var expected in row.GetProperty("WordFieldGlyphs").EnumerateArray())
                {
                    var page = pages[expected.GetProperty("Page").GetInt32() - 1];
                    var actual = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                        .Single(show => show.Text.Trim() == expected.GetProperty("Text").GetString());
                    TestAssert.True(Math.Abs(actual.Size - expected.GetProperty("Size").GetDouble()) < .1d,
                        "The evaluated field retains its independently observed glyph size with native and portable fonts.");
                    if (compareWord) TestAssert.True(Math.Abs(actual.X - expected.GetProperty("X").GetDouble()) < 1d &&
                        Math.Abs(page.Height - actual.Y - expected.GetProperty("Y").GetDouble()) < 1d,
                        "The evaluated field retains its independent one-point Word origin.");
                }
            }
        }
    }

    private static string Case(string file) => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
        "..", "..", "..", "Cases", "CompositionProbes", file));
}
