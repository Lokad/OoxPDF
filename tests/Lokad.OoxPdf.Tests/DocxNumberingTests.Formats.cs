using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxNumberingTests
{
    public static void DocxSymbolMinusBulletPaintsPortableUnicodeWithoutChangingSource() =>
        AssertLegacyBulletPaintsPortableUnicode("\uF02D", "\u2212", "Symbol", "Wingdings");

    public static void DocxSymbolRoundBulletPaintsPortableUnicodeWithoutChangingSource() =>
        AssertLegacyBulletPaintsPortableUnicode("\uF0B7", "\u2022", "Symbol", "Wingdings");

    public static void DocxWingdingsCheckBulletPaintsPortableUnicodeWithoutChangingSource() =>
        AssertLegacyBulletPaintsPortableUnicode("\uF0FC", "\u2713", "Wingdings", "Symbol");

    private static void AssertLegacyBulletPaintsPortableUnicode(string privateMarker, string unicode, string family, string otherFamily)
    {
        const string prose = "Independent list item";
        var resolver = new PortableBulletResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(resolver, mode, geometry);
            var literal = Render(unicode, "DejaVu Sans");
            var symbol = Render(privateMarker, family);
            var literalInk = PortableRenderingTests.ReadPaintedSourceLabels(literal.Page, [unicode, prose]);
            var symbolInk = PortableRenderingTests.ReadPaintedSourceLabels(symbol.Page, [unicode, prose]);
            TestAssert.True(literalInk[0].SequenceEqual(symbolInk[0]) && literalInk[1].SequenceEqual(symbolInk[1]),
                "The legacy symbol matches the literal Unicode bullet's visible glyph and following text placement.");
            TestAssert.True(symbolInk[0][0].Origin.X < symbolInk[1][0].Origin.X &&
                symbolInk[0][0].Origin.Y == symbolInk[1][0].Origin.Y,
                "The generated symbol paints before its paragraph text on the same baseline.");
            TestAssert.True(literal.Diagnostics.Concat(symbol.Diagnostics).All(d => d.Id != "FONT_MISSING_GLYPHS"),
                "Both spellings have complete visible glyph coverage in the pinned substitute.");

            var other = Render(privateMarker, otherFamily);
            PortableRenderingTests.ReadPaintedSourceLabel(other.Page, prose);
            string otherText = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(other.Page)
                .Select(show => show.Text));
            TestAssert.DoesNotContain(unicode, otherText);
            TestAssert.Contains($"U+{(int)privateMarker[0]:X4}", other.Diagnostics.Single(d => d.Id == "FONT_MISSING_GLYPHS").Message);

            (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) Render(string marker, string markerFamily)
            {
                string level = FormatLevel(0, "bullet", 1, marker, $$"""
                    <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
                    <w:rPr><w:rFonts w:ascii="{{markerFamily}}" w:hAnsi="{{markerFamily}}"/></w:rPr>
                    """);
                var document = ReadFormatNumbering(level, FormatParagraph(0), mode: mode);
                var label = TestAssert.NotNull(document.Paragraphs.Single().ListLabel);
                TestAssert.Equal(marker, label.Text);
                TestAssert.Equal(marker, label.LevelTextValue);
                TestAssert.Equal(markerFamily, label.Style.Fonts.Ascii);
                var diagnostics = new List<OoxPdfDiagnostic>();
                var page = renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
                return (page, diagnostics);
            }
        }
    }

    public static void DocxPortableProseFallbackKeepsHollowListBullets()
    {
        const string primaryFamily = "Malgun Gothic";
        const string portableFamily = "DejaVu Sans";
        const string preferredFamily = "Arial";
        const string hollow = "\u25E6";
        const string filled = "\u2022";
        const string prose = "Independent list item";
        var fonts = new Dictionary<string, byte[]>
        {
            [primaryFamily] = BulletFont(primaryFamily, 0x2022),
            [portableFamily] = BulletFont(portableFamily, 0x25E6)
        };
        var portable = new FontTests.FamilyFontResolver(fonts, primaryFamily);
        var preferred = new FontTests.FamilyFontResolver(new Dictionary<string, byte[]>(fonts)
        {
            [preferredFamily] = BulletFont(preferredFamily, 0x25E6)
        }, primaryFamily);
        FontFaceResolution primary = portable.Resolve(new FontRequest(primaryFamily));
        FontFaceResolution exact = portable.Resolve(new FontRequest(portableFamily));
        FontFaceResolution documentFallback = preferred.Resolve(new FontRequest(preferredFamily));
        var order = DocxFontFallbackRules.ResolveCandidateResolutions(portable, null, primaryFamily,
            primary, documentFallback, includeEastAsian: false);
        TestAssert.True(order.Select(face => face.ResolvedFamily).SequenceEqual([primaryFamily, preferredFamily, portableFamily]),
            "The exact portable prose face follows the established document fallback.");
        var alias = new PortableProseSubstitutionResolver(portable, exact with { ResolvedFamily = "Another Family" });
        var substitute = new PortableProseSubstitutionResolver(portable, exact with { IsFallback = true });
        foreach (var refused in new[] { alias, substitute })
        {
            var candidates = DocxFontFallbackRules.ResolveCandidateResolutions(refused, null, primaryFamily,
                primary, null, includeEastAsian: false);
            TestAssert.Equal(1, candidates.Count);
        }

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            string levels = FormatLevel(0, "bullet", 1, filled, MarkerProperties(720)) +
                FormatLevel(1, "bullet", 1, hollow, MarkerProperties(1120));
            var document = ReadFormatNumbering(levels, FormatParagraph(0) + FormatParagraph(1), mode: mode);
            AssertFormatLabels(document, [filled, hollow]);

            var recovered = Paint(portable, hollow, portableFamily);
            var prior = Paint(preferred, hollow, preferredFamily);
            var missing = Paint(substitute, "?", primaryFamily);
            TestAssert.Equal(prior.Marker, recovered.Marker);
            TestAssert.Equal(prior.Filled, recovered.Filled);
            TestAssert.Equal(missing.Filled, recovered.Filled);
            TestAssert.True(recovered.Prose.SequenceEqual(prior.Prose) && recovered.Prose.SequenceEqual(missing.Prose),
                "Changing marker coverage leaves both list text origins unchanged.");
            TestAssert.True(recovered.Marker.X > recovered.Filled.X,
                "The deeper marker retains its authored list indent.");

            ((double X, double Y) Marker, (double X, double Y) Filled, (double X, double Y)[] Prose)
                Paint(IFontResolver resolver, string marker, string expectedFamily)
            {
                var geometry = mode == OoxPdfDocxMarkupMode.Final
                    ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                    : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
                var diagnostics = new List<OoxPdfDiagnostic>();
                var page = new DocxRenderer(resolver, mode, geometry)
                    .RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
                var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, honorActualText: false);
                var hollowShow = shows.Single(show => show.Text == marker);
                var filledShow = shows.Single(show => show.Text == filled);
                TestAssert.Equal(expectedFamily, hollowShow.Font.Font.FamilyName);
                TestAssert.Equal(primaryFamily, filledShow.Font.Font.FamilyName);
                TestAssert.Equal(marker == "?" ? 1 : 0, diagnostics.Count(d => d.Id == "FONT_MISSING_GLYPHS"));
                if (marker == "?")
                    TestAssert.Contains("U+25E6", diagnostics.Single(d => d.Id == "FONT_MISSING_GLYPHS").Message);
                var paintedProse = shows.Where(show => show.Text == prose).Select(show => (show.X, show.Y)).ToArray();
                TestAssert.Equal(2, paintedProse.Length);
                return ((hollowShow.X, hollowShow.Y), (filledShow.X, filledShow.Y), paintedProse);
            }
        }

        static string MarkerProperties(int left) =>
            $"""<w:pPr><w:ind w:left="{left}" w:hanging="360"/></w:pPr>""";

        static byte[] BulletFont(string family, int marker)
        {
            var original = OpenTypeFont.Load(TestFontBuilder.CreateFontWithFamilyNames((0x0409, family)));
            var mappings = TestFontBuilder.AllCodePoints().ToDictionary(codepoint => original.MapCodePoint(codepoint));
            mappings[original.MapCodePoint('o')] = marker;
            TestAssert.True(OpenTypeFontSubsetter.TryCreate(original, mappings, default, out var subset, out var reason),
                reason ?? "Expected the test font to map its bullet.");
            return subset!.Bytes;
        }
    }

    private sealed class PortableProseSubstitutionResolver(IFontResolver inner, FontFaceResolution substitution) : IFontResolver
    {
        public FontFaceResolution Resolve(FontRequest request) =>
            request.FamilyName == "DejaVu Sans" ? substitution : inner.Resolve(request);
    }

    public static void DocxListFormatsResolveReferencedLevelsAndConcreteOverrides()
    {
        string levels = FormatLevel(0, "upperRoman", 4, "%1.") +
            FormatLevel(1, "lowerLetter", 27, "%1.%2)") + FormatLevel(2, "decimalZero", 3, "%1.%2.%3");
        string body = string.Concat(new[] { 0, 1, 1, 2, 0, 1, 2 }.Select(level => FormatParagraph(level)));
        Check([], ["IV.", "IV.aa)", "IV.bb)", "IV.bb.03", "V.", "V.aa)", "V.aa.03"]);
        Check([Override(0, FormatLevel(0, "upperLetter", 26, "%1."))],
            ["Z.", "Z.aa)", "Z.bb)", "Z.bb.03", "AA.", "AA.aa)", "AA.aa.03"]);
        Check([Override(0, FormatLevel(0, "upperLetter", 26, "%1.")), Override(2, FormatLevel(2, "lowerRoman", 9, "%1/%2/%3"))],
            ["Z.", "Z.aa)", "Z.bb)", "Z/bb/ix", "AA.", "AA.aa)", "AA/aa/ix"]);

        void Check(string[] overrides, string[] expected)
        {
            var document = ReadFormatNumbering(levels, body, string.Concat(overrides));
            AssertFormatLabels(document, expected);
        }
        static string Override(int level, string definition) => $"<w:lvlOverride w:ilvl=\"{level}\">{definition}</w:lvlOverride>";
    }

    public static void DocxListFormatTransitionsKeepStartsAndCounterRestarts()
    {
        foreach (var row in new (string Format, int Start, string[] Expected)[]
        {
            ("decimal", 9, ["9)", "10)", "11)"]), ("decimalZero", 9, ["09)", "10)", "11)"]),
            ("lowerRoman", 3, ["iii)", "iv)", "v)"]), ("upperRoman", 8, ["VIII)", "IX)", "X)"]),
            ("upperRoman", 39, ["XXXIX)", "XL)", "XLI)"]),
            ("lowerLetter", 25, ["y)", "z)", "aa)"]), ("upperLetter", 52, ["ZZ)", "AAA)", "BBB)"]),
            ("futureFormat", 17, ["17)", "18)", "19)"]), ("upperRoman", 4000, ["4000)", "4001)", "4002)"])
        })
        {
            AssertFormatLabels(ReadFormatNumbering(FormatLevel(0, row.Format, row.Start, "%1)"),
                string.Concat(Enumerable.Repeat(FormatParagraph(0), 3))), row.Expected);
        }
        string levels = FormatLevel(0, "upperRoman", 3, "%1.") + FormatLevel(1, "lowerLetter", 2, "%1/%2");
        string start = "<w:lvlOverride w:ilvl=\"1\"><w:startOverride w:val=\"26\"/></w:lvlOverride>";
        AssertFormatLabels(ReadFormatNumbering(levels, string.Concat(new[] { 0, 1, 1, 0, 1 }.Select(level => FormatParagraph(level))), start),
            ["III.", "III/z", "III/aa", "IV.", "IV/z"]);
    }

    public static void DocxListLegalNumberingOwnsAllReferencedFormats()
    {
        foreach (string legal in new[] { "", "<w:isLgl/>", "<w:isLgl w:val=\"true\"/>", "<w:isLgl w:val=\"0\"/>" })
        {
            string levels = FormatLevel(0, "upperRoman", 4, "%1.") + FormatLevel(1, "lowerLetter", 27, "%1/%2") +
                FormatLevel(2, "decimalZero", 3, "%1/%2/%3", legal);
            bool enabled = legal.Contains("<w:isLgl/>", StringComparison.Ordinal) || legal.Contains("true", StringComparison.Ordinal);
            AssertFormatLabels(ReadFormatNumbering(levels, FormatParagraph(0) + FormatParagraph(1) + FormatParagraph(2)),
                ["IV.", "IV/aa", enabled ? "4/27/3" : "IV/aa/03"]);
        }
        string replacement = "<w:lvlOverride w:ilvl=\"1\">" + FormatLevel(1, "upperLetter", 2, "%1-%2", "<w:isLgl w:val=\"false\"/>") + "</w:lvlOverride>";
        foreach (var (template, rootLabel) in new[] { ("%1 literal %x", "ix literal %x"), ("%1/%2/%9 literal %x", "") })
        {
            string definitions = FormatLevel(0, "lowerRoman", 9, template) +
                FormatLevel(1, "upperLetter", 2, "%1-%2", "<w:isLgl/>");
            AssertFormatLabels(ReadFormatNumbering(definitions, FormatParagraph(0) + FormatParagraph(1), replacement),
                [rootLabel, "ix-B"]);
        }

        string levelsWithLegalChild = FormatLevel(0, "upperRoman", 4, "%1") +
            FormatLevel(1, "upperLetter", 2, "%1/%2", "<w:isLgl/>");
        string suppressedAncestor = "<w:lvlOverride w:ilvl=\"0\">" + FormatLevel(0, "none", 4, "%1") + "</w:lvlOverride>";
        AssertFormatLabels(ReadFormatNumbering(levelsWithLegalChild, FormatParagraph(0) + FormatParagraph(1), suppressedAncestor),
            ["", "/2"]);
    }

    public static void DocxListFormatsKeepOriginalAndCurrentRevisionCounters()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var document = DocxInlineCompositionTests.ReadMutation("CompositionProbes/numbering-mark-math-body", mode,
                false, false, (_, _, _) => { }, packageChange: archive =>
                {
                    XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                    var entry = archive.GetEntry("word/numbering.xml")!;
                    XDocument xml; using (var input = entry.Open()) xml = XDocument.Load(input);
                    foreach (var format in xml.Descendants(w + "numFmt")) format.SetAttributeValue(w + "val", "upperRoman");
                    entry.Delete(); using var output = archive.CreateEntry("word/numbering.xml").Open(); xml.Save(output);
                });
            var labels = DocxBlockTraversal.EnumerateSourceParagraphs(document).Where(p => p.ListLabel is not null)
                .Select(p => p.ListLabel!).ToArray();
            TestAssert.True(labels.Select(label => label.Text).SequenceEqual(new[] { "I.", "II.", "III." }), "Current counters resolve Roman labels before layout.");
            TestAssert.True(labels.Select(label => label.NumberingChange?.PreviousText).SequenceEqual(
                mode == OoxPdfDocxMarkupMode.AllMarkup ? new string?[] { null, "I.", "II." } : [null, null, null]),
                "The original timeline uses the same format and its own counter values.");
        }
    }

    public static void DocxRightAlignedBodyListMarkersRetainSuffixAndContinuation()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var right = Paint("right");
            var left = Paint("left");
            TestAssert.Equal(left, Paint(null));
            TestAssert.Equal(right, Paint("end"));
            TestAssert.True(right.FirstMarker < left.FirstMarker && right.SecondMarker < right.FirstMarker,
                "The longer marker extends farther left from the same numbering anchor.");
            TestAssert.True(Math.Abs(right.FirstText - right.Continuation) < .001d &&
                Math.Abs(right.SecondText - right.Continuation) < .001d && left.FirstText > left.Continuation,
                "Right-aligned markers clear the hanging indent without consuming another suffix tab.");

            var explicitTab = Paint("right", numberingTab: true);
            TestAssert.Equal(right.FirstMarker, explicitTab.FirstMarker);
            TestAssert.True(explicitTab.FirstText > right.FirstText, "An authored numbering tab still owns the suffix position.");

            var rightSpace = Paint("right", "space");
            var leftSpace = Paint("left", "space");
            TestAssert.True(Math.Abs(leftSpace.FirstText - rightSpace.FirstText -
                (leftSpace.FirstMarker - rightSpace.FirstMarker)) < .01d,
                $"A space suffix retains its gap measured from the painted marker edge: {leftSpace} vs {rightSpace}.");
            TestAssert.Equal(Paint("left", bidi: true), Paint("right", bidi: true));
            TestAssert.Equal(Paint("left", inCell: true), Paint("right", inCell: true));

            (double FirstMarker, double SecondMarker, double FirstText, double SecondText, double Continuation)
                Paint(string? justification, string suffix = "tab", bool numberingTab = false, bool bidi = false, bool inCell = false)
            {
                string alignment = justification is null ? "" : $"<w:lvlJc w:val=\"{justification}\"/>";
                string properties = "<w:numPr><w:numId w:val=\"1\"/></w:numPr>" +
                    (numberingTab ? "<w:tabs><w:tab w:val=\"num\" w:pos=\"1080\"/></w:tabs>" : "") +
                    (bidi ? "<w:bidi/>" : "") + "<w:ind w:left=\"720\" w:hanging=\"90\"/>";
                string items = $"<w:p><w:pPr>{properties}</w:pPr><w:r><w:t>First word</w:t><w:br/><w:t>Continuation</w:t></w:r></w:p>" +
                    $"<w:p><w:pPr>{properties}</w:pPr><w:r><w:t>Second word</w:t></w:r></w:p>";
                if (inCell) items = "<w:tbl><w:tblGrid><w:gridCol w:w=\"5000\"/></w:tblGrid><w:tr><w:tc>" + items + "</w:tc></w:tr></w:tbl>";
                var document = ReadFormatNumbering(FormatLevel(0, "decimal", 9, "%1.",
                    $"<w:suff w:val=\"{suffix}\"/>{alignment}"), items, mode: mode);
                var page = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
                var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, honorActualText: false);
                double X(string text) => shows.Single(show => show.Text == text).X;
                return (X("9."), X("10."), X("First word"), X("Second word"), X("Continuation"));
            }
        }
    }

    private static void AssertFormatLabels(DocxDocument document, string[] expected) =>
        TestAssert.True(document.Paragraphs.Select(p => p.ListLabel?.Text).SequenceEqual(expected),
            "Expected " + string.Join(" | ", expected) + "; actual " + string.Join(" | ", document.Paragraphs.Select(p => p.ListLabel?.Text)));

    private static string FormatLevel(int level, string format, int start, string text, string extra = "") =>
        $"<w:lvl w:ilvl=\"{level}\"><w:start w:val=\"{start}\"/><w:numFmt w:val=\"{format}\"/><w:lvlText w:val=\"{text}\"/>{extra}</w:lvl>";

    private static string FormatParagraph(int level) => $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>Independent list item</w:t></w:r></w:p>";

    private static DocxDocument ReadFormatNumbering(string levels, string body, string overrides = "",
        OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final)
    {
        using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>""",
            ["_rels/.rels"] = """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="document" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>""",
            ["word/_rels/document.xml.rels"] = """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="numbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>""",
            ["word/numbering.xml"] = "<w:numbering xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:abstractNum w:abstractNumId=\"7\">" + levels + "</w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"7\"/>" + overrides + "</w:num></w:numbering>",
            ["word/document.xml"] = "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>" + body + "</w:body></w:document>"
        });
        return new DocxReader().Read(OoxPackage.Open(input, default), null, default, mode);
    }

    private sealed class PortableBulletResolver : IFontResolver
    {
        private readonly PortableRenderingTests.PinnedResolver pinned = new();

        public FontFaceResolution Resolve(FontRequest request)
        {
            var resolution = pinned.Resolve(request);
            return request.FamilyName is "Symbol" or "Wingdings" ? resolution with { IsFallback = true } : resolution;
        }
    }
}
