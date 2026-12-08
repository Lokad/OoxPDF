using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxMergedCellOnOnePagePaintsItsSourceAndShadingOnce() =>
        CheckAlignedMergedSourcePaint(spansPages: false);

    public static void DocxAlignedMergedSourcePaintsOnceAcrossPages() =>
        CheckAlignedMergedSourcePaint(spansPages: true);

    private static void CheckAlignedMergedSourcePaint(bool spansPages)
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (string alignment in spansPages ? new[] { "center", "bottom" } : new[] { "top", "center", "bottom" })
        {
            const string label = "MERGED OWNER";
            string rows = string.Concat(Enumerable.Range(1, 3).Select(index => $$"""
                <w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="960" w:hRule="exact"/></w:trPr>
                  <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>
                    {{(index == 1 ? "<w:vMerge w:val=\"restart\"/>" : "<w:vMerge/>")}}
                    <w:shd w:val="clear" w:fill="204060"/><w:vAlign w:val="{{alignment}}"/>
                  </w:tcPr>{{(index == 1 ? Text(label) : "<w:p/>")}}</w:tc>
                  <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{{Text($"ROW {index}")}}</w:tc>
                </w:tr>
                """));
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/document.xml"] = $$"""
                    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
                      <w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
                        <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>{{rows}}</w:tbl>
                      <w:sectPr><w:pgSz w:w="8640" w:h="{{(spansPages ? 2300 : 6000)}}"/>
                        <w:pgMar w:top="480" w:bottom="480" w:left="720" w:right="720" w:header="240" w:footer="240" w:gutter="0"/>
                      </w:sectPr>
                    </w:body></w:document>
                    """
            });
            using var package = OoxPackage.Open(input, default);
            var source = new DocxReader().Read(package, null, default, markupMode: mode);
            var geometry = mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var pages = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry)
                .RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(spansPages ? 3 : 1, pages.Length);
            var pageTexts = pages.Select(DocxPageFootnoteNumberingTests.DecodeText).ToArray();
            string text = string.Concat(pageTexts);
            foreach (string value in new[] { label, "ROW 1", "ROW 2", "ROW 3" })
                TestAssert.Equal(1, text.Split(value, StringSplitOptions.None).Length - 1);
            foreach (var page in pages)
            {
                TestAssert.Equal(1, page.Content.Split("0.125 0.251 0.376 rg", StringSplitOptions.None).Length - 1);
                var fill = Regex.Match(page.Content,
                    @"(?m)^0\.125 0\.251 0\.376 rg\r?\n[-\d.]+ [-\d.]+ 150 (?<height>[\d.]+) re f\b");
                TestAssert.True(fill.Success, "The merged cell emits its shaded rectangle at the authored width.");
                TestAssert.Equal(spansPages ? 48d : 144d,
                    double.Parse(fill.Groups["height"].Value, CultureInfo.InvariantCulture));
            }
            if (spansPages)
            {
                for (int i = 0; i < pages.Length; i++)
                    TestAssert.Contains($"ROW {i + 1}", pageTexts[i]);
                int owner = alignment == "center" ? 1 : 2;
                PortableRenderingTests.ReadPaintedSourceLabel(pages[owner], label);
            }
        }

        static string Text(string value) => $"""
            <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>{value}</w:t></w:r>
            </w:p>
            """;
    }

    public static void DocxInlineCompositionAdmittedMergeContentAppearsOnceAcrossRowsAndPages()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent merged-source anchors require installed Windows fonts.");
        CheckMergedSourceConsumption(null);
    }

    public static void DocxInlineCompositionAdmittedMergeSpansMatchIndependentWordFlow()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent span flow requires installed Windows fonts.");
        CheckMergedSourceConsumption(null, "merged-span-admission-office.json");
    }

    internal static void CheckMergedSourceConsumption(IFontResolver? resolver,
        string goldenFile = "merged-source-consumption-office.json")
    {
        using var gold = JsonDocument.Parse(File.ReadAllText(NestedMathCasePath(goldenFile)));
        foreach (var row in gold.RootElement.GetProperty("Rows").EnumerateArray())
        {
            string id = row.GetProperty("Id").GetString()!;
            TestAssert.Equal(row.GetProperty("InputSha256").GetString(), Convert.ToHexString(
                SHA256.HashData(File.ReadAllBytes(NestedMathCasePath(id + ".docx")))));
            int equations = row.GetProperty("SourceEquations").GetInt32();
            bool final = row.GetProperty("Mode").GetString() == "final-preserve";
            var mode = final ? OoxPdfDocxMarkupMode.Final : OoxPdfDocxMarkupMode.AllMarkup;
            List<(int Page, string Text, double X, double Y)>? originalMath = null;
            foreach (bool transformed in new[] { false, true })
            {
                var source = ReadMutation("CompositionProbes/" + id, mode, transformed, transformed);
                var diagnostics = new List<Lokad.OoxPdf.Diagnostics.OoxPdfDiagnostic>();
                var pages = new DocxRenderer(resolver, mode, final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup).RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
                TestAssert.True(diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"), "Merge continuations cannot remove their supported source mathematics.");
                string text = string.Concat(pages.Select(DocxPageFootnoteNumberingTests.DecodeText));
                TestAssert.Equal(equations, text.Split("Before inline", StringSplitOptions.None).Length - 1);
                TestAssert.Equal(equations, text.Split("after equation.", StringSplitOptions.None).Length - 1);
                foreach (string expected in new[] { "Before public math table.", "After public math table." })
                    TestAssert.Contains(expected, text);
                if (id.Contains("page-boundary", StringComparison.Ordinal))
                    foreach (string marker in new[] { "Side row 1.", "Side row 2." })
                        TestAssert.Equal(1, text.Split(marker, StringSplitOptions.None).Length - 1);
                if (id.Contains("two-owners", StringComparison.Ordinal)) TestAssert.Contains("Tail after first owner.", text);
                var math = new List<(int Page, string Text, double X, double Y)>();
                for (int page = 0; page < pages.Length; page++)
                {
                    var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(pages[page], usePageCoordinates: true)
                        .Where(show => pages[page].Fonts.Any(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal) &&
                            ReferenceEquals(font.Font, show.Font))).ToArray();
                    math.AddRange(shows.Select(show => (page + 1, show.Text, show.X, show.Y)));
                }
                TestAssert.Equal(4 * equations, math.Count);
                if (resolver is null)
                {
                    TestAssert.Equal(row.GetProperty("Pages").GetInt32(), pages.Length);
                    foreach (var pair in math.Zip(row.GetProperty("MathAnchors").EnumerateArray()))
                        TestAssert.True(pair.First.Page == pair.Second.GetProperty("Page").GetInt32() &&
                            pair.First.Text == pair.Second.GetProperty("Text").GetString() &&
                            Math.Abs(pair.First.Y - pair.Second.GetProperty("Y").GetDouble()) < 1d,
                            "Each source fraction is painted once at its independent Word page/baseline. Absolute cell-left/row-flow residuals remain explicit.");
                    if (row.TryGetProperty("FlowAnchors", out var flow))
                    {
                        var prose = pages.SelectMany((page, index) =>
                            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                                .GroupBy(show => show.Y).Select(group => (Page: index + 1, Y: group.Key,
                                    Text: string.Concat(group.OrderBy(show => show.X).Select(show => show.Text)).Trim()))).ToArray();
                        foreach (var anchor in flow.EnumerateArray())
                        {
                            string expected = anchor.GetProperty("Text").GetString()!;
                            var actual = prose.Single(line => line.Text == expected);
                            TestAssert.True(actual.Page == anchor.GetProperty("Page").GetInt32() &&
                                Math.Abs(actual.Y - anchor.GetProperty("Y").GetDouble()) < 1d,
                                "Complete span admission preserves independent Word following-flow/page anchors, including side cells and authored row floors.");
                        }
                    }
                }
                if (originalMath is not null)
                    foreach (var pair in originalMath.Zip(math))
                        TestAssert.True(pair.First.Page == pair.Second.Page && pair.First.Text == pair.Second.Text &&
                            Math.Abs(pair.First.X - pair.Second.X) < .002d && Math.Abs(pair.First.Y - pair.Second.Y) < .002d,
                            "Bookmarks and unchanged-format run splitting cannot reset merged-source ownership.");
                originalMath = math;
            }
        }
    }

    public static void DocxInlineCompositionMergeConsumptionRequiresCompleteAdmittedFrames()
    {
        foreach (string variant in new[] { "complete", "unmeasured", "center", "fixed", "dynamic", "oversized" })
        {
            var source = ReadMutation("CompositionProbes/merged-span-three-rows", OoxPdfDocxMarkupMode.Final, false, false,
                (xml, w, _) =>
                {
                    var table = xml.Root!.Element(w + "body")!.Element(w + "tbl")!;
                    var first = table.Element(w + "tr")!;
                    if (variant == "center")
                        first.Element(w + "tc")!.Element(w + "tcPr")!.Element(w + "vAlign")!.SetAttributeValue(w + "val", "center");
                    if (variant == "fixed")
                        foreach (var row in table.Elements(w + "tr"))
                            row.AddFirst(new XElement(w + "trPr", new XElement(w + "trHeight",
                                new XAttribute(w + "val", "100"), new XAttribute(w + "hRule", "exact"))));
                    if (variant == "dynamic")
                        first.Element(w + "tc")!.Element(w + "p")!.Add(new XElement(w + "fldSimple", new XAttribute(w + "instr", " PAGE "),
                            new XElement(w + "r", new XElement(w + "t", "1"))));
                    if (variant == "oversized")
                    {
                        var section = xml.Root!.Element(w + "body")!.Element(w + "sectPr")!;
                        section.Element(w + "pgSz")!.SetAttributeValue(w + "h", "3000");
                        section.Element(w + "pgMar")!.SetAttributeValue(w + "top", "200");
                        section.Element(w + "pgMar")!.SetAttributeValue(w + "bottom", "200");
                    }
                });
            var equation = source.Tables.Single().Rows[0].Cells[0].Paragraphs[0].Equations.Single();
            var prepared = variant == "unmeasured" ? null :
                new Dictionary<DocxEquation, DocxPreparedMathParagraph>(ReferenceEqualityComparer.Instance)
                { [equation] = variant == "oversized"
                    ? new(equation, new(18d, 180d, 20d, []), 180d, 200d)
                    : new(equation, new(18d, 12d, 4d, []), 16d, 20d) };
            var layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(source, new DocxTests.FamilyWidthTextMeasurer(), default, mathEquations: prepared);
            var rows = layout.Pages.SelectMany(page => page.Items.OfType<DocxTableRowLayout>()).ToArray();
            TestAssert.True(rows[0].Cells[0].TextLines.Count != 0, "The restart retains its original source content.");
            foreach (var cell in rows.Skip(1).Select(row => row.Cells[0]))
            {
                TestAssert.True(ReferenceEquals(source.Tables.Single().Rows[0].Cells[0], cell.VisualCell),
                    "Consumption retains visual ownership for shading, borders and source inspection.");
                TestAssert.True((cell.TextLines.Count == 0) == (variant == "complete"),
                    $"Merge variant '{variant}' must follow its measured source admission.");
            }
        }
    }
}
