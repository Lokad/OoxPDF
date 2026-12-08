using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static class DocxNativeMathTests
{
    public static void DocxNativeSpacedDisplayOperatorsWrapCompleteGroupsAndRespectWordJoiners()
    {
        const string operators = "∑∏∐⋃⋂⨀";
        const string expected = "∑aknk=1∏aknk=1∐aknk=1⋃aknk=1⋂aknk=1⨀aknk=1";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            string? fittedContent = null;
            foreach (var (bodyWidth, joins) in new[] { (420, false), (420, true), (170, false), (170, true), (15, false) })
            {
                var source = DocxInlineCompositionTests.ReadMutation("docx-omml-fraction-after", mode, false, false,
                    (xml, w, m) =>
                    {
                        XElement Run(string text) => new(m + "r", new XElement(w + "rPr",
                            new XElement(w + "sz", new XAttribute(w + "val", "24"))), new XElement(m + "t", text));
                        XElement Prose(string text) => new(w + "p", new XElement(w + "r", new XElement(w + "t", text)));
                        XElement Value(string property, string value) => new(m + property, new XAttribute(m + "val", value));
                        XElement Nary(char symbol) => new(m + "nary", new XElement(m + "naryPr", Value("chr", symbol.ToString()),
                            Value("limLoc", "undOvr")), new XElement(m + "sub", Run("k=1")), new XElement(m + "sup", Run("n")),
                            new XElement(m + "e", new XElement(m + "sSub", new XElement(m + "e", Run("a")),
                                new XElement(m + "sub", Run("k")))));
                        var display = new XElement(m + "oMath", operators.SelectMany((symbol, i) =>
                            new[] { Nary(symbol), Run(joins && i < operators.Length - 1 ? "\u2003\u2060" : "\u2003") }));
                        var body = xml.Descendants(w + "body").Single();
                        body.ReplaceNodes(Prose("Before"), new XElement(w + "p",
                            new XElement(w + "pPr", new XElement(w + "keepNext"), new XElement(w + "spacing", new XAttribute(w + "line", "240"),
                                new XAttribute(w + "lineRule", "auto"))),
                            new XElement(m + "oMathPara", display)), Prose("After"),
                            new XElement(w + "sectPr", new XElement(w + "pgSz", new XAttribute(w + "w", (bodyWidth + 72) * 20),
                                new XAttribute(w + "h", 10000)), new XElement(w + "pgMar", new XAttribute(w + "left", 720),
                                new XAttribute(w + "right", 720), new XAttribute(w + "top", 720), new XAttribute(w + "bottom", 720))));
                    });
                var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
                var diagnostics = new List<OoxPdfDiagnostic>();
                var page = renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single();
                var glyphs = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
                    usePageCoordinates: true, fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal))
                    .Where(g => !string.IsNullOrWhiteSpace(g.Text)).ToArray();
                bool paints = bodyWidth == 420 || bodyWidth == 170 && !joins;
                TestAssert.Equal(!paints, diagnostics.Any(d => d.Id == "DOCX_UNSUPPORTED_EQUATION"));
                TestAssert.Equal(paints ? expected : "", string.Concat(glyphs.Select(g => g.Text)).Normalize(NormalizationForm.FormKD));
                var anchors = glyphs.Where(g => g.Text.Length == 1 && operators.Contains(g.Text[0])).ToArray();
                if (bodyWidth == 420)
                {
                    if (joins) TestAssert.Equal(fittedContent, page.Content);
                    else fittedContent = page.Content;
                    TestAssert.True(anchors.Max(g => g.Y) - anchors.Min(g => g.Y) < 2d,
                        "A fitting row keeps one baseline with font-owned operator offsets.");
                }
                if (bodyWidth == 170 && !joins)
                {
                    TestAssert.True(anchors.Max(g => g.Y) - anchors.Min(g => g.Y) > 12d,
                        "Overwide groups occupy distinct lines.");
                    TestAssert.True(glyphs.All(g => g.X >= 36d && g.X < 36d + bodyWidth),
                        "All source operands and controls paint inside the body measure.");
                    var prose = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true,
                        fontResourceFilter: name => !name.StartsWith("Eq", StringComparison.Ordinal)).ToArray();
                    TestAssert.Equal("BeforeAfter", string.Concat(prose.Select(g => g.Text).Where(text => !string.IsNullOrWhiteSpace(text))));
                    TestAssert.True(prose[^1].Y < glyphs.Min(g => g.Y), "Following prose clears the entire display stack.");
                }
            }
        }
    }

    public static void DocxNativeWideArrowsHatAndVectorKeepOneLogicalMarkAndOwnedBar()
    {
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true),
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        foreach (bool unknownWideMark in new[] { false, true })
        {
            var source = DocxInlineCompositionTests.ReadMutation("docx-omml-fraction-after", OoxPdfDocxMarkupMode.Final, false, false,
                (xml, w, m) =>
                {
                    XElement Run(string text) => new(m + "r", new XElement(w + "rPr",
                        new XElement(w + "sz", new XAttribute(w + "val", "24"))), new XElement(m + "t", text));
                    XElement Value(string property, string value) => new(m + property, new XAttribute(m + "val", value));
                    XElement Mark(string type, string operand, params XElement[] properties) =>
                        new(m + type, new XElement(m + (type + "Pr"), properties), new XElement(m + "e", Run(operand)));
                    var row = new[]
                    {
                        Mark("groupChr", "x+y+z+w", Value("chr", "→"), Value("pos", "top"), Value("vertJc", "bot")),
                        Mark("groupChr", "x+y+z+w", Value("chr", "←"), Value("pos", "bot"), Value("vertJc", "top")),
                        Mark("acc", "x+y+z", Value("chr", unknownWideMark ? "\u0303" : "\u0302")),
                        Mark("bar", "x+y+z", Value("pos", "top")),
                        Mark("acc", "AB+BC", Value("chr", "\u20D7")),
                    };
                    xml.Descendants(m + "oMath").Single().ReplaceNodes(row.SelectMany(g => new[] { g, Run(" ") }));
                });
            var equation = source.Paragraphs.SelectMany(p => p.Equations).Single();
            TestAssert.Equal(!unknownWideMark, DocxMathLayout.TryGetRuns(equation, default, out _));
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single();
            if (unknownWideMark)
            {
                TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_UNSUPPORTED_EQUATION") &&
                    page.Fonts.All(f => !f.ResourceName.StartsWith("Eq", StringComparison.Ordinal)),
                    "The unqualified wide tilde keeps the complete equation fallback.");
                continue;
            }
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"), "The complete mixed row paints.");
            var paintedHat = new List<ushort>();
            var logical = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: false, honorActualText: true,
                fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal), glyphPaint: glyph =>
                {
                    if (glyph.Unicode == 0x0302) paintedHat.Add(glyph.Cid);
                    return 0d;
                }).ToArray();
            TestAssert.Equal("x+y+z+w→x+y+z+w←x+y+z\u0302x+y+zAB+BC\u20D7",
                string.Concat(logical.Select(g => g.Text).Where(text => !string.IsNullOrWhiteSpace(text)))
                    .Normalize(NormalizationForm.FormKD));
            foreach (char mark in "→←\u20D7")
                TestAssert.Equal(1, System.Text.RegularExpressions.Regex.Matches(page.Content, $"/ActualText <FEFF{(int)mark:X4}>").Count);
            var font = page.Fonts.Single(f => f.ResourceName.StartsWith("Eq", StringComparison.Ordinal)).Font;
            TestAssert.True(font.Font.TryGetLargestMathHorizontalVariant(font.Font.MapCodePoint(0x0302), default, out var largest) &&
                font.TryGetEncodedCid(largest.Glyph, 0x0302, out ushort cid) && paintedHat.SequenceEqual([cid]),
                "The widest validated fixed hat owns its own emitted Unicode and only one painted glyph.");
            TestAssert.Equal(1, System.Text.RegularExpressions.Regex.Matches(page.Content, @" re f").Count);
        }
    }

    public static void DocxNativeHorizontalGroupCharactersKeepLiteralInkAndOneLogicalMark()
    {
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true),
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var groups = new[] { ("a+b+c+d", '⏞', true), ("a+b+c+d", '⏟', false), ("x+y+z", '⏜', true), ("x+y+z", '⏝', false) };
        foreach (bool mismatched in new[] { false, true })
        {
            var source = DocxInlineCompositionTests.ReadMutation("docx-omml-fraction-after", OoxPdfDocxMarkupMode.Final, false, false,
                (xml, w, m) =>
                {
                    XElement Run(string text) => new(m + "r", new XElement(w + "rPr",
                        new XElement(w + "sz", new XAttribute(w + "val", "24"))), new XElement(m + "t", text));
                    XElement Value(string property, string value) => new(m + property, new XAttribute(m + "val", value));
                    var row = groups.Select((g, index) => new XElement(m + "groupChr", new XElement(m + "groupChrPr",
                        Value("chr", g.Item2.ToString()), Value("pos", g.Item3 ? "top" : "bot"),
                        Value("vertJc", g.Item3 && !(mismatched && index == 0) ? "bot" : "top")),
                        new XElement(m + "e", Run(g.Item1))));
                    xml.Descendants(m + "oMath").Single().ReplaceNodes(row.SelectMany(g => new[] { g, Run(" ") }));
                });
            var equation = source.Paragraphs.SelectMany(p => p.Equations).Single();
            TestAssert.Equal(!mismatched, DocxMathLayout.TryGetRuns(equation, default, out var runs));
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single();
            if (mismatched)
            {
                TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_UNSUPPORTED_EQUATION") &&
                    page.Fonts.All(f => !f.ResourceName.StartsWith("Eq", StringComparison.Ordinal)),
                    "A group with mismatched placement and alignment keeps the complete fallback.");
                continue;
            }
            TestAssert.Equal(4, runs.SelectMany(run => run.ControlOwners).OfType<DocxMathGroupCharacter>().Count());
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"), "The four horizontal controls paint as one row.");
            var program = OpenTypeFont.Load(page.Fonts.Single(f => f.ResourceName.StartsWith("Eq", StringComparison.Ordinal))
                .Font.FontProgramBytes.ToArray());
            var actual = new List<(double Left, double Right, double Bottom, double Top, double Size)>();
            var logical = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, honorActualText: true,
                fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal), glyphPaint: glyph =>
                {
                    if (char.IsWhiteSpace(char.ConvertFromUtf32(glyph.Unicode), 0)) return 0d;
                    TestAssert.True(program.TryGetGlyphBounds(glyph.Cid, out var ink) && ink.XMin < ink.XMax && ink.YMin < ink.YMax,
                        "A physical part must use a real embedded outline.");
                    double scale = glyph.Size / program.UnitsPerEm;
                    actual.Add((glyph.Matrix.M31 + ink.XMin * scale, glyph.Matrix.M31 + ink.XMax * scale,
                        glyph.Matrix.M32 + ink.YMin * scale, glyph.Matrix.M32 + ink.YMax * scale, glyph.Size));
                    return 0d;
                }).ToArray();
            string expected = string.Concat(groups.Select(g => g.Item1 + g.Item2));
            TestAssert.Equal(expected, string.Concat(logical.Select(g => g.Text).Where(text => !string.IsNullOrWhiteSpace(text)))
                .Normalize(NormalizationForm.FormKC));
            var bases = actual.Where(g => g.Size == 12d).ToArray();
            TestAssert.Equal(24, bases.Length);
            int offset = 0;
            foreach (var (operand, mark, above) in groups)
            {
                var span = bases.AsSpan(offset, operand.Length).ToArray();
                offset += operand.Length;
                double start = (span[0].Left + span[0].Right) / 2d;
                double end = (span[^1].Left + span[^1].Right) / 2d;
                var parts = actual.Where(g => g.Size < 12d && g.Right >= start && g.Left <= end).ToArray();
                TestAssert.True(parts.Length > 2 && parts.Min(g => g.Left) < start && parts.Max(g => g.Right) > end,
                    "The mark assembly spans the first and last operand glyphs.");
                TestAssert.True(above ? parts.Min(g => g.Bottom) > span.Max(g => g.Top) :
                    parts.Max(g => g.Top) < span.Min(g => g.Bottom), "The full mark ink remains on its authored side.");
                string actualText = $"/ActualText <FEFF{(int)mark:X4}>";
                TestAssert.Equal(1, System.Text.RegularExpressions.Regex.Matches(page.Content, actualText).Count);
            }
        }
    }

    public static void DocxNativeDirectAccentsAndBarsKeepBaseStyleAndMarkMeaning()
    {
        const string marks = "\u0307\u0308\u20DB\u0302\u030C\u0303\u0306\u0301\u0300\u0305\u033F\u20D7";
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true),
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        string? directPaint = null;
        foreach (var (wide, kern) in new (bool Wide, string? Kern)[]
            { (false, null), (false, "0"), (false, "24"), (false, "invalid"), (true, null) })
        {
            var source = DocxInlineCompositionTests.ReadMutation("docx-omml-fraction-after", OoxPdfDocxMarkupMode.Final, false, false,
                (xml, w, m) =>
                {
                    XElement Run(string text) => new(m + "r", new XElement(w + "rPr",
                        new XElement(w + "sz", new XAttribute(w + "val", "24"))), new XElement(m + "t", text));
                    XElement Decoration(string kind, string property, string value, string operand) =>
                        new(m + kind, new XElement(m + (kind + "Pr"), new XElement(m + property, new XAttribute(m + "val", value))),
                            new XElement(m + "e", Run(operand)));
                    XElement overbar = Decoration("bar", "pos", "top", "AB");
                    if (kern is not null)
                        overbar.Element(m + "barPr")!.Add(new XElement(m + "ctrlPr", new XElement(w + "rPr",
                            new XElement(w + "kern", new XAttribute(w + "val", kern)),
                            new XElement(w + "sz", new XAttribute(w + "val", "24")))));
                    var row = marks.Select((mark, i) => Decoration("acc", "chr", mark.ToString(), wide && i == 0 ? "a+b" : "a"))
                        .Append(overbar).Append(Decoration("bar", "pos", "bot", "x"));
                    xml.Descendants(m + "oMath").Single().ReplaceNodes(row.SelectMany(decoration => new[] { decoration, Run(" ") }));
                });
            var equation = source.Paragraphs.SelectMany(p => p.Equations).Single();
            bool supported = !wide && (kern is null or "0");
            TestAssert.Equal(supported, DocxMathLayout.TryGetRuns(equation, default, out var runs));
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single();
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: false, honorActualText: true,
                fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal))
                .Where(g => !string.IsNullOrWhiteSpace(g.Text)).ToArray();
            if (!supported)
            {
                TestAssert.Equal(0, shows.Length);
                TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_UNSUPPORTED_EQUATION"),
                    "A wide accent or a nonzero or invalid bar kerning threshold takes the complete equation fallback.");
                continue;
            }
            directPaint ??= page.Content;
            TestAssert.Equal(directPaint, page.Content);
            TestAssert.True(runs.SelectMany(run => run.ControlOwners).OfType<DocxMathDecoration>().Count() == 14,
                "Each authored accent and rule retains its control owner during glyph discovery.");
            TestAssert.Equal(string.Concat(marks.Select(mark => "𝑎" + mark)) + "𝐴𝐵𝑥", string.Concat(shows.Select(g => g.Text)));
            for (int i = 0; i < marks.Length; i++)
                TestAssert.True(shows[2 * i].Size == 12d && shows[2 * i + 1].Size < shows[2 * i].Size &&
                    shows[2 * i + 1].Y > shows[2 * i].Y, "The compact mark sits above its unchanged italic basis.");
            var rules = System.Text.RegularExpressions.Regex.Matches(page.Content, @"[\d.\-]+ ([\d.\-]+) [\d.\-]+ ([\d.\-]+) re f");
            TestAssert.Equal(2, rules.Count);
            TestAssert.True(Read(rules[0], 1) > shows[^3].Y && Read(rules[1], 1) + Read(rules[1], 2) < shows[^1].Y,
                "The two independent rules enclose the top and bottom sides without displacing their bases.");
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"), "The complete supported display paints.");
        }

        static double Read(System.Text.RegularExpressions.Match match, int group) =>
            double.Parse(match.Groups[group].Value, System.Globalization.CultureInfo.InvariantCulture);
    }

    public static void DocxNativeLiteralLimitsKeepCompleteFunctionRowAndOwnedTiers()
    {
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true),
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        foreach (string control in new[] { "literal", "fenced-fraction", "structured-exponent", "structured-label" })
        {
            bool fenced = control is "fenced-fraction" or "structured-exponent";
            var source = DocxInlineCompositionTests.ReadMutation("docx-omml-fraction-after", OoxPdfDocxMarkupMode.Final, false, false,
                (xml, _, m) =>
                {
                    XElement Run(string text, bool upright = false) => new(m + "r",
                        upright ? new XElement(m + "rPr", new XElement(m + "sty", new XAttribute(m + "val", "p"))) : null,
                        new XElement(m + "t", text));
                    XElement Limit(string tag, XElement basis, XElement label) =>
                        new(m + tag, new XElement(m + "e", basis), new XElement(m + "lim", label));
                    XElement Delimiter(params XElement[] content) => new(m + "d", new XElement(m + "e", content));
                    XElement Function(XElement name, params XElement[] argument) =>
                        new(m + "func", new XElement(m + "fName", name), new XElement(m + "e", argument));
                    XElement Script(string role, XElement basis, XElement label) =>
                        new(m + (role == "sup" ? "sSup" : "sSub"), new XElement(m + "e", basis), new XElement(m + role, label));

                    XElement math = xml.Descendants(m + "oMath").Single();
                    if (fenced)
                    {
                        XElement exponent = control == "structured-exponent" ? Script("sup", Run("n"), Run("i")) : Run("n");
                        var fraction = new XElement(m + "f", new XElement(m + "num", Run("1")), new XElement(m + "den", Run("n")));
                        math.ReplaceNodes(Function(Run("sin", upright: true), Script("sup", Run("θ"), Run("2"))), Run("+"),
                            Function(Run("cos", upright: true), Script("sup", Run("θ"), Run("2"))), Run("=1"), Run(" "),
                            Function(Limit("limLow", Run("lim", upright: true), Run("n→∞")),
                                Script("sup", Delimiter(Run("1+"), fraction), exponent)), Run("=e"));
                        return;
                    }
                    XElement label = control == "structured-label" ? Script("sub", Run("x"), Run("i")) : Run("x∈S");
                    math.ReplaceNodes(Function(Limit("limLow", Run("max", upright: true), label), Run("f"), Delimiter(Run("x"))), Run(" "),
                        Limit("limUpp", Run("A"), Run("def")), Run(" "), Function(Run("log", upright: true), Script("sub", Run("b"), Run("x"))));
                });
            var equation = source.Paragraphs.SelectMany(p => p.Equations).Single();
            bool admitted = control is "literal" or "fenced-fraction";
            TestAssert.Equal(admitted, DocxMathLayout.TryGetRuns(equation, default, out var runs));
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single();
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, honorActualText: true,
                fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal))
                .Where(g => !string.IsNullOrWhiteSpace(g.Text)).ToArray();
            if (!admitted)
            {
                TestAssert.Equal(0, shows.Length);
                TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_UNSUPPORTED_EQUATION"),
                    "Structured limit labels and deeper superscripts on a fenced fraction retain complete fallback.");
                continue;
            }
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"), "The complete authored display paints.");
            string painted = string.Concat(shows.Select(g => g.Text)).Normalize(NormalizationForm.FormKC);
            if (fenced)
            {
                var delimiterSource = runs.Single(s => s.ControlOwners.Any(owner => owner is DocxMathDelimiter));
                TestAssert.Equal("1+", delimiterSource.Run.Text.Text);
                TestAssert.Equal(0, delimiterSource.ScriptLevel);
                TestAssert.Equal(1, runs[^2].ScriptLevel);
                TestAssert.Equal("sinθ2+cosθ2=1limn→∞(1+1n)n=e", painted);
                TestAssert.Equal(1, System.Text.RegularExpressions.Regex.Matches(page.Content, @" re f").Count);
                TestAssert.True(shows[22].Size == shows[23].Size && shows[25].Size < shows[23].Size &&
                    shows[25].X > shows[24].X && shows[25].Y > shows[24].Y && shows[22].Y > shows[23].Y,
                    "The display fraction retains both full-size operands and its exterior exponent starts beyond the closing mark.");
                continue;
            }
            TestAssert.Equal("0,1,0,0,0,0,1,0,0,0,1", string.Join(',', runs.Select(run => run.ScriptLevel)));
            TestAssert.Equal("maxx∈Sf(x)Adeflogbx", painted);
            TestAssert.True(shows[3].Y < shows[0].Y && shows[11].Y > shows[10].Y &&
                shows[3].Size < shows[0].Size && shows[11].Size < shows[10].Size,
                "The reduced lower and upper labels paint on opposite sides of the common baseline.");
            TestAssert.True(shows[3].X > shows[0].X && shows[5].X < shows[6].X &&
                shows[11].X < shows[10].X && shows[13].X > shows[10].X,
                "The lower label sits beneath its wider name and the upper label straddles its narrower base.");
        }
    }

    public static void DocxNativeAlignedStaticFramesRetainOfficeBodyAndFooterSlots()
    {
        RequireMathFont();
        foreach ((string suffix, double bodyY, double followingY) in new[]
        {
            ("header-center11", 672.22d, 687.77d), ("header-right18", 666.17d, 681.72d),
            ("footer-center11", 676.20d, 138.79d), ("footer-right18", 676.20d, 138.79d)
        })
        {
            var renderer = new DocxRenderer(null, OoxPdfDocxMarkupMode.AllMarkup,
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var emission = renderer.InspectTextEmission(NamedFixture("docx-static-frame-source-" + suffix));
            var body = emission.Lines.First(line => !line.IsStaticStory && line.SourceBlockIndex == 0);
            var following = emission.Lines.Single(line => line.IsStaticStory && line.SourceParagraphIndex == 1);
            TestAssert.True(Math.Abs(body.Segments[0].BaselineY - bodyY) < .08d &&
                Math.Abs(following.Segments[0].BaselineY - followingY) < .23d,
                "Natural static alignment shares source-frame origins; body and footer retain independent Word slots.");
        }
    }

    public static void DocxNativeScaledStaticFramesKeepFooterVisibleAndHeaderBodyInOfficeSlots()
    {
        RequireMathFont();
        foreach ((string fixture, double firstBody, double followingStatic) in new[]
        {
            ("docx-static-frame-plain-header-comment11", 672.22d, 687.77d),
            ("docx-static-frame-plain-header-comment18", 666.17d, 681.72d),
            ("docx-static-math-frame-header-comment", 661.37d, 676.92d),
            ("docx-static-frame-plain-footer-comment11", 676.20d, 138.79d),
            ("docx-static-frame-plain-footer-comment18", 676.20d, 138.79d),
            ("docx-static-math-frame-footer-comment", 676.20d, 138.79d)
        })
        {
            DocxDocument document = NamedFixture(fixture);
            var renderer = new DocxRenderer(null, OoxPdfDocxMarkupMode.AllMarkup,
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var emission = renderer.InspectTextEmission(document);
            var body = emission.Lines.First(line => !line.IsStaticStory && line.SourceBlockIndex == 0);
            var following = emission.Lines.Single(line => line.IsStaticStory && line.SourceParagraphIndex == 1);
            TestAssert.True(Math.Abs(body.Segments[0].BaselineY - firstBody) < .08d,
                "Header overflow uses the source frame once; an already scaled displacement cannot select the body pin.");
            TestAssert.True(Math.Abs(following.Segments[0].BaselineY - followingStatic) < .23d &&
                following.Segments[0].BaselineY > 0d,
                "Independent Word slots keep complete footer blocks on the page across prose sizes and math.");
        }
    }

    public static void DocxStaticMathSourcesRetainPartCountsAndSharedIdentityWithoutAReaderSink()
    {
        DocxDocument document = NamedFixture("docx-omml-static-guard-shared-variants");
        var part = document.EquationParts.Single(p => p.PartName == "/word/header1.xml");
        TestAssert.Equal(1, part.SourceCount);
        var candidates = DocxTests.EnumerateStaticMathCandidates(document, default).ToArray();
        TestAssert.Equal(1, candidates.Length);
        TestAssert.True(new[] { "default", "first" }.All(variant => ReferenceEquals(candidates[0].Paragraph,
                DocxBlockTraversal.EnumerateDirectParagraphs(document.HeaderBodyElementsByType[variant]).First())),
            "Repeated story variants share one parsed paragraph and one preparation owner.");
        TestAssert.True(document.EquationDiagnostics.Any(d => d.Id == "DOCX_UNSUPPORTED_EQUATION" && d.PartName == part.PartName),
            "A later renderer retains the source warning even when reading had no diagnostic sink and no body equation.");
        DocxDocument mixed = NamedFixture("docx-omml-static-guard-mixed-fallback");
        TestAssert.Equal(1, DocxTests.EnumerateStaticMathCandidates(mixed, default).Count());
        using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
        TestAssert.Throws<OperationCanceledException>(() => DocxTests.EnumerateStaticMathCandidates(document, cancelled.Token).ToArray());
    }

    public static void DocxNativeStaticMathRetainsStoryFlowAndPerPartDiagnosticScope()
    {
        RequireMathFont();
        foreach (string owner in new[] { "header", "footer" })
        foreach ((string shape, string meaning) in new[] { ("literal", "x−y"), ("fraction", "x+2y"), ("script", "αi2"), ("root", "√x+1") })
        {
            DocxDocument document = NamedFixture("docx-omml-static-" + owner + "-" + shape);
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
            string decoded = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
            TestAssert.Contains(meaning, decoded);
            TestAssert.Contains("Following public " + owner + " prose.", decoded);
            TestAssert.Contains("Before public math table.", decoded);
            TestAssert.True(diagnostics.Count(d => d.Id == "DOCX_APPROXIMATED_EQUATION" && d.PartName == "/word/" + owner + "1.xml") == 1 &&
                diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"), "Complete story math diagnoses its own part rather than the main document.");
        }
        foreach ((string kind, int approximated, int ignored, int pages) in new[]
            { ("partial", 1, 0, 1), ("mixed-fallback", 1, 0, 1), ("shared-variants", 1, 0, 2), ("body-and-header", 2, 0, 1) })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var output = Renderer().RenderPagesAsync(NamedFixture("docx-omml-static-guard-" + kind), diagnostics.Add, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(pages, output.Length);
            TestAssert.True(approximated == diagnostics.Count(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                ignored == diagnostics.Count(d => d.Id == "DOCX_UNSUPPORTED_EQUATION"),
                $"Part diagnostics for {kind}: expected {approximated} approximate/{ignored} ignored; got " +
                $"{diagnostics.Count(d => d.Id == "DOCX_APPROXIMATED_EQUATION")} approximate/{diagnostics.Count(d => d.Id == "DOCX_UNSUPPORTED_EQUATION")} ignored.");
            if (kind == "mixed-fallback") TestAssert.True(output.All(page =>
                DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC).Contains("x+2y", StringComparison.Ordinal)),
                "The shared ordered path retains a supported fraction beside static prose.");
            if (kind == "shared-variants") TestAssert.True(output.All(page => DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC).Contains("x+2y", StringComparison.Ordinal)),
                "The shared original equation paints on both selected pages while part diagnostics are deduplicated.");
        }
    }

    public static void DocxNativeIsolatedInlineMathUsesOfficeDisplayStyleWithoutChangingSource()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] { ("body-literal", "x−y"), ("body-fraction-left", "x+2y"),
            ("body-fraction-center", "x+2y"), ("body-fraction-right", "x+2y"), ("body-script", "αi2"),
            ("body-root", "√x+1"), ("cell-fraction-left", "x+2y"), ("cell-fraction-right", "x+2y") })
        {
            DocxDocument document = NamedFixture("docx-omml-isolated-inline-" + suffix);
            DocxParagraph paragraph = suffix.StartsWith("cell", StringComparison.Ordinal)
                ? document.Tables.Single().Rows.Single().Cells.Single().Paragraphs.Single()
                : document.Paragraphs.Single(p => p.Equations.Count != 0);
            DocxEquation original = paragraph.Equations.Single();
            TestAssert.True(!original.Display && ReferenceEquals(original, DocxMathParagraphPolicy.GetStandaloneRow(paragraph)),
                "An isolated inline source owns standalone Office layout without rewriting its metadata.");
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
            string decoded = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
            TestAssert.Contains(meaning, decoded);
            TestAssert.Contains("Before public math table.", decoded);
            TestAssert.Contains("After public math table.", decoded);
            TestAssert.True(!original.Display && ReferenceEquals(original, paragraph.Equations.Single()) &&
                diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Painted standalone content retains source identity and accurate scope diagnostics.");
        }
    }

    public static void DocxNativeTableInlineMathRetainsProseWrappingAndWholeFallbacks()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] { ("literal", "x−y"), ("fraction", "x+2y"),
            ("script", "αi2"), ("root", "√x+1"), ("wrap-fraction", "x+2y"), ("exact50-fraction", "x+2y") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-table-inline-" + suffix), diagnostics.Add, default).ToBlockingEnumerable().Single();
            string decoded = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
            TestAssert.Contains(meaning, decoded);
            foreach (string word in new[] { "Before", "inline", "after", "equation.", "After public math table." })
                TestAssert.Contains(word == "equation." && suffix == "wrap-fraction" ? "equation" : word, decoded);
            TestAssert.True(!decoded.Contains('\u200B') && diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"), "Painted inline cell equations retain prose and accurate scope diagnostics.");
        }
        foreach (string suffix in new[] { "unfit-fallback", "multiple-fallback" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-table-inline-" + suffix), diagnostics.Add, default).ToBlockingEnumerable().Single();
            if (suffix == "multiple-fallback")
            {
                string content = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
                TestAssert.True(content.Split("x+2y", StringSplitOptions.None).Length - 1 == 2 &&
                    diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                    diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                    "Both fitting inline fractions share the ordered cell path without content loss.");
                continue;
            }
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_UNSUPPORTED_EQUATION") &&
                diagnostics.All(d => d.Id != "DOCX_APPROXIMATED_EQUATION") &&
                !page.Fonts.Any(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal)),
                "Unfit inline cell equations keep the whole fallback without publishing unused fonts.");
        }
    }

    public static void DocxNativeTableFramesRetainPageCountsAndFollowingProse()
    {
        RequireMathFont();
        foreach ((string suffix, int count) in new[] { ("row-fit", 1), ("row-overflow", 2),
            ("align-top", 1), ("align-center", 1), ("align-bottom", 1),
            ("frame-large120", 3), ("frame-oversize160", 3), ("plain-row-fit275", 2), ("plain-row-overflow280", 3) })
        {
            var pages = Renderer().RenderPagesAsync(NamedFixture("docx-omml-table-frame-" + suffix), null, CancellationToken.None).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(count, pages.Length);
            string first = DocxPageFootnoteNumberingTests.DecodeText(pages[0]);
            string last = DocxPageFootnoteNumberingTests.DecodeText(pages[^1]);
            TestAssert.Contains("Before public math table.", first);
            TestAssert.Contains("After public math table.", last);
            TestAssert.True(pages.Take(pages.Length - 1).All(page => !DocxPageFootnoteNumberingTests.DecodeText(page).Contains("After public math table.", StringComparison.Ordinal)),
                "Following prose must appear once on its final frame, including when the table alone occupies a fresh page.");
        }
    }

    public static void DocxNativeTableDisplayMathRetainsCellsProseAndDeclaredClips()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] { ("literal", "x−y"), ("fraction", "x+2y"),
            ("script", "αi2"), ("two-columns", "x+2y"), ("paragraph-flow", "x+2y") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-table-display-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            string decoded = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
            TestAssert.Contains(meaning, decoded);
            TestAssert.Contains("Before public math table.", decoded);
            TestAssert.Contains("After public math table.", decoded);
            if (suffix == "two-columns") { TestAssert.Contains("Public adjacent cell.", decoded); }
            if (suffix == "paragraph-flow") { TestAssert.Contains("Before cell equation.", decoded); TestAssert.Contains("After cell equation.", decoded); }
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Painted table equations replace their ignored-source warning while retaining approximate scope.");
        }
        var fixedDiagnostics = new List<OoxPdfDiagnostic>();
        PdfPage fixedRow = Renderer().RenderPagesAsync(NamedFixture("docx-omml-table-display-fixed-row-guard"), fixedDiagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        TestAssert.True(fixedDiagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && fixedDiagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION") &&
            fixedRow.Fonts.Any(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal)),
            "A known fixed frame paints through its existing clip instead of dropping the equation.");
    }

    public static void DocxNativeDeclaredTableMathSharesHeightAlignmentAndSourceFallbacks()
    {
        RequireMathFont();
        foreach (string suffix in new[] { "exact50-top", "exact50-center", "exact50-bottom", "minimum20-top",
            "minimum50-center", "minimum50-bottom", "default-minimum50", "exact0-top", "minimum0-top" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-table-declared-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("x+2y", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Resolved declared frames retain their native equation through shared measurement, alignment and clipping.");
        }
        foreach (string suffix in new[] { "unknown-rule", "negative-height", "missing-height" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-table-declared-guard-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_UNSUPPORTED_EQUATION") &&
                !page.Fonts.Any(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal)),
                "Unknown, invalid or unresolved row frames retain source fallback without unused math fonts.");
        }
    }

    public static void DocxNativeCasesRetainMathematicalMinusAndNormalHyphenMeaning()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[]
        {
            ("display-literal", "{xif x≥0−xotherwise"), ("inline-literal", "{xif x≥0−xotherwise"),
            ("display-fraction", "{x+1yif y≠00otherwise"), ("display-script", "{xi2if i≥0−xotherwise"),
            ("minus-unary", "−x"), ("minus-binary", "x−y"), ("minus-upright", "x−y"),
            ("hyphen-normal", "x-y"), ("minus-explicit", "x−y")
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-cases-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Piecewise grouping, every cell, scripts/fraction and normal punctuation must retain native mathematical meaning.");
        }
    }

    public static void DocxNativeFunctionBoundariesRetainNeighborsAndPunctuationMeaning()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] { ("literal-ordinary", "sinxb"), ("literal-binary", "sinx+b"),
            ("literal-relation", "sinx=b"), ("normal-ordinary", "logxb"), ("fraction-ordinary", "sinxkb"),
            ("matrix-fenced-ordinary", "det(abcd)b"), ("literal-open", "sinx(b)"), ("literal-close", "sinx)"),
            ("literal-punctuation", "sinx,"), ("normal-punctuation", "logx,"), ("fraction-punctuation", "sinxk,"), ("matrix-fenced-punctuation", "det(abcd),") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-function-boundary-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Outgoing application spacing retains every argument, neighbor and punctuation glyph.");
        }
    }

    public static void DocxNativeFunctionMatrixArgumentsRetainNameCellsAndMetricOnlyOwners()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] { ("display-literal", "detabcd"), ("inline-normal", "trabcd"),
            ("display-grouped", "detabbccccdeeee"), ("inline-hidden", "detbc"), ("display-fenced", "det(abcd)"),
            ("inline-matrix-control20", "detabcd"), ("inline-function-control20", "detabcd"), ("inline-mixed-control20", "adetabcdb") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-function-matrix-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Bounded applications retain their upright name and every matrix cell through shared ownership and measurement.");
            if (suffix == "inline-normal")
            {
                var fonts = page.Fonts.Where(f => f.ResourceName.StartsWith("Eq", StringComparison.Ordinal)).ToArray();
                TestAssert.True(fonts.Length == 1 && fonts[0].Font.Font.FamilyName.Contains("Arial", StringComparison.OrdinalIgnoreCase),
                    "Normal names/cells publish only their painted font despite two mathematical metric controls.");
            }
        }
    }

    public static void DocxNativeMatrixFencesRetainNestedControlsAndIndependentPaintFonts()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] { ("display-round", "(abcd)"), ("inline-brackets", "[abcd]"),
            ("display-three-rows", "(abcdef)"), ("inline-hidden", "(bc)"), ("inline-all-normal", "(abcd)"),
            ("inline-matrix-control20", "(abcd)"), ("display-fence-control20", "(abcd)") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-matrix-fenced-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Bounded fenced grids preserve all source cells and both nested controls.");
            if (suffix == "inline-all-normal")
            {
                var fonts = page.Fonts.Where(f => f.ResourceName.StartsWith("Eq", StringComparison.Ordinal)).ToArray();
                TestAssert.True(fonts.Length == 2 && fonts.Any(f => f.Font.Font.FamilyName.Contains("Arial", StringComparison.OrdinalIgnoreCase)) &&
                    fonts.Any(f => f.Font.Font.FamilyName.Contains("Cambria", StringComparison.OrdinalIgnoreCase)),
                    "Normal cells and painted fences publish their independent faces; the inner metric control adds no third resource.");
            }
        }
    }

    public static void DocxNativeMatrixMixedRowsRetainNeighborAndIndependentGridMeaning()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] { ("display-binary", "a+abcd=b"), ("inline-binary", "a+abcd=b"),
            ("display-ordinary", "aabcdb"), ("inline-ordinary", "aabcdb"), ("inline-adjacent12-20", "aabcdabcdb"),
            ("inline-adjacent20-12", "aabcdabcdb"), ("display-grouped-minimum", "a+abbccccdeeee=b"), ("inline-hidden", "a+bc=b") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-matrix-mixed-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "The existing structured-row composer retains every literal neighbor and independently controlled matrix.");
        }
    }

    public static void DocxNativeMatrixColumnSpacingRetainsOrderedCellMeaning()
    {
        RequireMathFont();
        foreach (string suffix in new[] { "display-minimum24", "inline-onehalf", "inline-exact6", "display-multiple2em",
            "inline-zero-gap-minimum12", "display-grouped-minimum18", "inline-double-control20" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-matrix-gap-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(suffix.Contains("grouped", StringComparison.Ordinal) ? "abbccccdeeee" : "abcd",
                DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Authored minimum widths and documented gap units retain complete ordered native cells.");
        }
    }

    public static void DocxNativeMatrixEmptyCellsRetainSparseMeaningAndKnownVisibility()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] { ("display-diagonal", "ad"), ("inline-antidiagonal", "bc"),
            ("display-empty-column", "abcd"), ("inline-empty-row", "abcd"), ("inline-first-empty-control20", "bcd"), ("inline-normal-diagonal", "ad"),
            ("display-diagonal-off", "ad"), ("display-diagonal-omitted", "ad") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-matrix-empty-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Hidden empty cells retain the surrounding painted source and explicit row/column slots.");
            if (suffix == "inline-normal-diagonal") TestAssert.True(page.Fonts.Where(f => f.ResourceName.StartsWith("Eq", StringComparison.Ordinal)).All(f =>
                f.Font.Font.FamilyName.Contains("Arial", StringComparison.OrdinalIgnoreCase)), "Empty slots do not publish the metric-only Cambria font.");
        }
    }

    public static void DocxNativeMatrixDefaultSpacingKeepsExistingGridMeaning()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] { ("display-literal-zero", "abcd"), ("inline-literal-empty", "abcd"),
            ("base-display-bot-three-rows-zero", "abcdef"), ("columns-display-grouped-empty", "abbccccdeeee"),
            ("structured-display-stack-zero", "akbcd"), ("structured-inline-fraction-top-control20-empty", "akbcd") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-matrix-spacing-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Explicit default spacing admits the same literal, column, base and structured grid capabilities.");
        }
    }

    public static void DocxNativeMatrixStructuredCellsRetainChildMeaningAndRules()
    {
        RequireMathFont();
        foreach (string suffix in new[] { "inline-fraction", "display-stack", "inline-script", "display-script", "inline-fraction-top-control20", "display-fraction-bot-right" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-matrix-structured-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(suffix.EndsWith("script", StringComparison.Ordinal) ? "aknbcd" : "akbcd",
                DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Bounded structured cells retain native numerator/denominator/script roles through matrix placement.");
        }
        var retained = Renderer().RenderPagesAsync(NamedFixture("docx-omml-matrix-display-fraction-cell"), null, CancellationToken.None).ToBlockingEnumerable().Single();
        TestAssert.Contains("akbcd", DocxPageFootnoteNumberingTests.DecodeText(retained).Normalize(NormalizationForm.FormKC));
    }

    public static void DocxNativeMatrixBaseJustificationPreservesOrderedCellMeaning()
    {
        RequireMathFont();
        foreach (string suffix in new[] { "display-top-literal", "display-bot-literal", "inline-top-literal", "inline-bot-literal",
            "inline-center-literal", "inline-empty-literal", "inline-top-control20", "display-bot-three-rows" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-matrix-base-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(suffix.EndsWith("three-rows", StringComparison.Ordinal) ? "abcdef" : "abcd",
                DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Known baseline alignment retains all native rows and cell meanings.");
        }
    }

    public static void DocxNativeMatrixColumnDeclarationsPreserveGroupedCellMeaning()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] { ("display-center", "abbcccd"), ("inline-left", "abbcccd"),
            ("inline-right", "abbcccd"), ("display-grouped", "abbccccdeeee"), ("inline-defaults", "abbcccd"), ("inline-control20-center", "abbcccd") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-matrix-columns-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Known column declarations retain ordered native cells through the existing grid owner.");
        }
    }

    public static void DocxNativeLiteralMatricesKeepOrderedCellsAndIndependentFonts()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] { ("display-literal", "abcd"), ("inline-literal", "abcd"),
            ("display-three-rows", "abcdef"), ("inline-control20", "abcd"), ("inline-normal-cell", "valuebcd"),
            ("inline-first20", "abcd"), ("inline-all-normal", "abcd") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-matrix-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Literal matrix grids retain ordered native cell glyphs without flattening or implicitly adding delimiters.");
            if (suffix == "inline-all-normal")
            {
                var fonts = page.Fonts.Where(f => f.ResourceName.StartsWith("Eq", StringComparison.Ordinal)).ToArray();
                TestAssert.True(fonts.Length == 1 && fonts[0].Font.Font.FamilyName.Contains("Arial", StringComparison.OrdinalIgnoreCase),
                    "An all-normal grid publishes only its painted Arial font; its mathematical control remains metric-only.");
            }
        }
    }

    public static void DocxNativeDelimitedSubformulasPreserveFunctionAndOrdinaryMeaning()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] { ("function-literal16", "sin(n+1)"), ("function-literal20", "sin(n+1)"),
            ("function-stack", "sin(n+1k)"), ("function-display-fraction", "sin(n+1k)"), ("ordinary-display-fraction", "a(n+1k)=b"),
            ("ordinary-inline-fraction", "a(n+1k)=b"), ("ordinary-inline-literal20", "a(n+1)=b"), ("function-fixed-literal20", "sin(n+1)") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-subformula-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Semantic delimiter classification retains every authored name, operand and ordinary-row neighbor.");
        }
    }

    public static void DocxNativeFractionDelimitersRetainChildRulesAndSourceMeaning()
    {
        RequireMathFont();
        foreach (string mode in new[] { "display", "inline" })
        foreach (string suffix in new[] { "", "-brackets", "-stack", "-child20", "-parent20" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-delimiter-{mode}-fraction{suffix}"), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(suffix == "-brackets" ? "[n+1k]" : "(n+1k)", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Bounded fractions/stacks retain readable grouped native source instead of disappearing with the enclosing delimiter.");
        }
        var composed = Renderer().RenderPagesAsync(NamedFixture("docx-omml-function-inline-sin-delimiter-fraction"), null, CancellationToken.None).ToBlockingEnumerable().Single();
        TestAssert.Contains("sin(n+1k)", DocxPageFootnoteNumberingTests.DecodeText(composed).Normalize(NormalizationForm.FormKC));
    }

    public static void DocxNativeMixedFunctionsKeepContextAndAdjacentSourceMeaning()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] {
            ("display-sin-literal-binary", "a+sinx=b"), ("display-sin-literal-ordinary", "asinx=b"),
            ("inline-sin-delimiter-binary", "a+sin(n+1)=b"), ("inline-sin-delimiter-ordinary", "asin(n+1)=b"),
            ("display-sin-fraction-binary", "a+sinxk=b"), ("inline-log-normal-both-ordinary", "alogx=b"),
            ("inline-cos-control20-ordinary", "acosx=b"),
            ("inline-sin-delimiter-ordinary-then-cos-control20", "asin(n+1)cosx=b"),
            ("inline-cos-control20-ordinary-then-sin-delimiter", "acosxsin(n+1)=b"),
            ("display-sin-literal-ordinary-parent20", "asinx=b"),
            ("inline-sin-delimiter-ordinary-parent20", "asin(n+1)=b"),
            ("inline-cos-control20-ordinary-parent16", "acosx=b") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-function-row-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Mixed functions retain prefix, argument, adjacent controls and outgoing relation source in native paint.");
        }
    }

    public static void DocxNativeFunctionsRetainNamesAndBoundedArgumentMeaning()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] { ("display-sin-literal", "sinx"), ("inline-sin-delimiter", "sin(n+1)"),
            ("display-log-script", "logx2"), ("inline-cos-control20", "cosx"), ("display-sin-fraction", "sinxk"),
            ("inline-log-normal-name", "logx"), ("inline-log-normal-both", "logx") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-function-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Known function names and bounded arguments retain actual native glyph/rule painting.");
            if (suffix == "inline-log-normal-both")
            {
                var fonts = page.Fonts.Where(f => f.ResourceName.StartsWith("Eq", StringComparison.Ordinal)).ToArray();
                TestAssert.True(fonts.Length == 1 && fonts[0].Font.Font.FamilyName.Contains("Arial", StringComparison.OrdinalIgnoreCase),
                    "A metric-only Cambria owner cannot publish an unused whole-font resource when every visible glyph uses Arial.");
            }
        }
    }

    public static void DocxNativeMixedNaryRowsKeepPrefixAndAdjacentControlMeaning()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning) in new[] {
            ("display-sum-binary", "a+\u2211xni=1=b"), ("display-product-binary", "a+\u220Fxni=1=b"),
            ("inline-sum-binary", "a+\u2211xni=1=b"), ("inline-product-binary", "a+\u220Fxni=1=b"), ("inline-integral-binary", "a+\u222Bx10=b"),
            ("display-sum-ordinary", "a\u2211xni=1=b"), ("inline-sum-ordinary", "a\u2211xni=1=b"),
            ("display-adjacent-product", "a\u2211xni=1\u220Fxni=1=b"), ("inline-adjacent-integral", "a\u2211xni=1\u222Bx10=b") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-nary-row-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Mixed rows retain all literal, body/limit and per-node operator source meaning.");
        }
    }

    public static void DocxNativeNaryGrowthPreservesOffAndFitsExplicitTallBodies()
    {
        RequireMathFont();
        foreach ((string suffix, string character, string body, string limits) in new[] {
            ("display-sum-off", "\u2211", "x", "ni=1"), ("display-product-off", "\u220F", "x", "ni=1"),
            ("inline-sum-off", "\u2211", "x", "ni=1"), ("inline-product-off", "\u220F", "x", "ni=1"), ("inline-integral-off", "\u222B", "x", "10"),
            ("display-sum-tall-off", "\u2211", "g+y", "ni=1"), ("display-sum-tall-on", "\u2211", "g+y", "ni=1"),
            ("display-sum-body24-on", "\u2211", "g+y", "ni=1"), ("display-sum-body48-on", "\u2211", "g+y", "ni=1"),
            ("display-product-body24-on", "\u220F", "g+y", "ni=1"), ("display-product-body48-on", "\u220F", "g+y", "ni=1"),
            ("inline-sum-body36-on", "\u2211", "g+y", "ni=1"), ("inline-integral-body36-on", "\u222B", "g+y", "10") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-nary-growth-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(character + body + limits, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Known growth-off/default and explicit body-fit roles retain native operator, body and limits.");
        }
    }

    public static void DocxNativeMixedDelimiterRowsKeepLiteralMeaningAndMultipleControls()
    {
        RequireMathFont();
        foreach (string mode in new[] { "display", "inline" })
        foreach ((string kind, string meaning) in new[] { ("single", "a+(n+1)=b"), ("multiple", "a+(n+1|k+2)=b"), ("mixed-growth", "a+(n+1)+(k+2)=b") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-delimiter-row-{mode}-{kind}"), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Supported mixed rows retain every literal, child argument and implicit delimiter control.");
        }
    }

    public static void DocxNativeInlineIntegralsRetainLiteralSizedAndStructuredBodyMeaning()
    {
        RequireMathFont();
        foreach ((string name, string meaning) in new[] { ("docx-omml-nary-inline-integral-subSup", "x"),
            ("docx-omml-integral-inline-size8", "x"), ("docx-omml-integral-inline-size16", "x"), ("docx-omml-integral-inline-size20", "x"),
            ("docx-omml-integral-inline-stacked-request", "x"), ("docx-omml-integral-inline-document-default", "x"),
            ("docx-omml-integral-inline-fraction-body", "xk"), ("docx-omml-integral-inline-script-body", "xi2") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture(name), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("\u222B" + meaning + "10", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Qualified inline integrals retain their native operator, body and both limits across font sizes and location requests.");
        }
    }

    public static void DocxNativeContourIntegralKeepsLiteralDelimiterBodyAndLimits()
    {
        RequireMathFont();
        foreach (bool nested in new[] { false, true })
        {
            var document = DocxInlineCompositionTests.ReadMutation("docx-omml-nary-inline-integral-subSup",
                OoxPdfDocxMarkupMode.Final, false, false, (xml, _, m) =>
                {
                    var nary = xml.Descendants(m + "nary").Single();
                    nary.Element(m + "naryPr")!.Element(m + "chr")!.SetAttributeValue(m + "val", "\u222E");
                    var body = nary.Element(m + "e")!;
                    var grouped = new XElement(m + "d", new XElement(m + "e", Run("x")));
                    if (nested)
                        grouped.Element(m + "e")!.Add(new XElement(m + "d", new XElement(m + "e", Run("y"))));
                    body.ReplaceNodes(Run("f"), grouped, Run("dx"));

                    XElement Run(string text) => new(m + "r", new XElement(m + "t", text));
                });
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(document, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            string text = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
            if (nested)
            {
                TestAssert.DoesNotContain("\u222E", text);
                TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_UNSUPPORTED_EQUATION"),
                    "A deeper delimiter cannot publish only part of the integral or omit a nested operand.");
            }
            else
            {
                TestAssert.Contains("\u222Ef(x)dx10", text);
                TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                    diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                    "The native integral includes its grouped literal argument and original limits.");
            }
        }
    }

    public static void DocxNativeNaryStructuredBodiesRetainFractionStackAndScriptMeaning()
    {
        RequireMathFont();
        foreach (string mode in new[] { "display", "inline" })
        foreach ((string kind, string body, string character, string meaning) in new[] {
            ("sum", "fraction", "\u2211", "xk"), ("product", "stack", "\u220F", "xk"), ("sum", "script", "\u2211", "xi2") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-nary-body-{mode}-{kind}-{body}"), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(character + meaning + "ni=1", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Bounded body boxes retain native operator, inner mathematical meaning and both outer limits.");
        }
    }

    public static void DocxNativeNaryDocumentDefaultsKeepSharedOwnerAndExplicitPrecedence()
    {
        RequireMathFont();
        foreach ((string suffix, string character, string? location) in new[] {
            ("display-sum-omitted", "\u2211", (string?)null), ("display-product-setting-side", "\u220F", null),
            ("display-sum-setting-stacked", "\u2211", null), ("inline-product-setting-stacked", "\u220F", null),
            ("display-sum-explicit-side", "\u2211", "subSup"), ("display-product-present-default", "\u220F", "undOvr"),
            ("display-product-setting-default", "\u220F", null), ("inline-sum-setting-side", "\u2211", null) })
        {
            var source = NamedFixture("docx-omml-nary-default-" + suffix);
            var equation = source.Paragraphs.SelectMany(p => p.Equations).Single();
            var nary = (DocxMathNary)equation.Content.Children.Single();
            TestAssert.True(ReferenceEquals(source.Settings.MathLimitSettings, equation.LimitSettings), "Equations share the document's immutable settings owner.");
            TestAssert.Equal(location, nary.LimitLocationValue);
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(source, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(character + "xni=1", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Document defaults and authored node precedence retain native body and limit painting.");
        }
    }

    public static void DocxNativeEmptyHiddenNaryLimitsRetainRemainingBodyAndArguments()
    {
        RequireMathFont();
        foreach (string mode in new[] { "display", "inline" })
        foreach ((string kind, string character, string hidden, string meaning) in new[] {
            ("sum", "\u2211", "lower", "xn"), ("product", "\u220F", "upper", "xi=1"), ("sum", "\u2211", "both", "x") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-nary-hidden-empty-{mode}-{kind}-{hidden}"), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(character + meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Empty hidden arguments retain native operator, body and visible limit painting.");
        }
    }

    public static void DocxNativeStoredHiddenNaryArgumentsReassignLiteralRoles()
    {
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true),
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        foreach (string mode in new[] { "display", "inline" })
        foreach (var (kind, operatorText, roleOrder) in new[]
        {
            ("sum-lower", "∑", "i=1n"), ("product-upper", "∏", "nx"), ("sum-both", "∑", "i=1nx")
        })
        {
            var source = NamedFixture($"docx-omml-nary-hidden-{mode}-{kind}");
            var equation = source.Paragraphs.SelectMany(p => p.Equations).Single();
            var nary = (DocxMathNary)equation.Content.Children.Single();
            TestAssert.True(DocxMathLayout.TryGetRuns(equation, CancellationToken.None, out var runs),
                "The complete reassigned formula participates in font discovery.");
            foreach (var row in new[] { nary.Subscript, nary.Superscript, nary.Body })
                TestAssert.Equal(1, runs.Count(run => ReferenceEquals(run.Run, row.Children.Single())));
            TestAssert.True(ReferenceEquals(nary, DocxMathLayout.GetControlSources(equation, CancellationToken.None).Single()),
                "The parsed operator remains the sole metric and paint owner.");

            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = renderer.RenderPagesAsync(source, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            var glyphs = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true,
                fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal)).ToArray();
            TestAssert.Equal(6, glyphs.Length);
            TestAssert.Equal(1, glyphs.Count(g => g.Text == operatorText));
            var cluster = roleOrder.Select(symbol => glyphs.Single(g =>
                g.Text.Normalize(NormalizationForm.FormKC) == symbol.ToString())).ToArray();
            for (int i = 1; i < cluster.Length; i++)
                TestAssert.True(cluster[i - 1].X < cluster[i].X && Math.Abs(cluster[i - 1].Y - cluster[i].Y) < .001d &&
                    cluster[i - 1].Size == cluster[i].Size, "Reassigned content paints in the evidenced role order and size.");
            var body = glyphs.Single(g => g.Text.Normalize(NormalizationForm.FormKC) == "x");
            if (kind == "sum-lower")
                TestAssert.True(cluster[0].Y > body.Y && cluster[0].Size < body.Size, "The lower text joins the surviving upper script.");
            else if (kind == "product-upper")
                TestAssert.True(glyphs.Single(g => g.Text.Normalize(NormalizationForm.FormKC) == "i").Y < body.Y,
                    "The visible lower script keeps its original role.");
            TestAssert.Contains("Following prose.", DocxPageFootnoteNumberingTests.DecodeText(page));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"), "All six glyphs paint through the native math path.");
        }
    }

    public static void DocxNativeSideNaryOperatorsKeepExplicitAndInlineLimitPlacement()
    {
        RequireMathFont();
        foreach ((string suffix, string character) in new[] { ("display-sum-subSup", "\u2211"), ("inline-sum-subSup", "\u2211"),
            ("inline-sum-undOvr", "\u2211"), ("inline-product-undOvr", "\u220F"),
            ("display-sum-subSup-control20", "\u2211"), ("inline-product-undOvr-body16", "\u220F") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-nary-" + suffix), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(character + "xni=1", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Qualified side limits retain native operator, body and both script arguments.");
        }
    }

    public static void DocxNativeStackedNaryOperatorsKeepBodyAndLimitMeaning()
    {
        RequireMathFont();
        foreach ((string kind, string character, string suffix) in new[] { ("sum", "\u2211", ""), ("product", "\u220F", ""),
            ("sum", "\u2211", "-control20"), ("product", "\u220F", "-body16") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-nary-display-{kind}-undOvr{suffix}"), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(character + "xni=1", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Stacked sum/product operators retain native body and both limits.");
        }
    }

    public static void DocxNativeDelimiterArgumentsKeepVisibleOrderAndEmptySeparators()
    {
        RequireMathFont();
        foreach(string placement in new[]{"display","inline"})
        foreach(string kind in new[]{"default","empty","large20"})
        {
            var diagnostics=new List<OoxPdfDiagnostic>();
            var page=Renderer().RenderPagesAsync(NamedFixture($"docx-omml-delimiter-arguments-{placement}-{kind}"),diagnostics.Add,CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(kind=="empty"?"(n+1k+2)":"(n+1|k+2)",DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d=>d.Id=="DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d=>d.Id!="DOCX_UNSUPPORTED_EQUATION"),
                "Supported argument lists retain actual native control and child glyph painting.");
        }
    }

    public static void DocxNativeFixedDelimitersRetainAuthoredGrowthAndChildSizes()
    {
        RequireMathFont();
        foreach(string placement in new[]{"display","inline"})
        foreach((string kind,double childSize,double controlSize) in new[]{("literal12",12d,12d),("literal20",20.04d,12d),("control20",12d,20.04d)})
        {
            var diagnostics=new List<OoxPdfDiagnostic>();
            var page=Renderer().RenderPagesAsync(NamedFixture($"docx-omml-delimiter-fixed-{placement}-{kind}"),diagnostics.Add,CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("(n+1)",DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            foreach(double size in new[]{childSize,controlSize})TestAssert.Contains(" "+size.ToString("0.##",System.Globalization.CultureInfo.InvariantCulture)+" Tf",page.Content);
            TestAssert.True(diagnostics.Any(d=>d.Id=="DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d=>d.Id!="DOCX_UNSUPPORTED_EQUATION"),
                "An authored growth-off flag must retain actual native delimiter painting.");
        }
    }

    public static void DocxNativeDelimiterHeightContrastsKeepParentFramesAndChildMeaning()
    {
        RequireMathFont();
        foreach(string placement in new[]{"display","inline"})
        foreach((string kind,string meaning,double size) in new[]{("literal16","(n+1)",15.96d),("literal20","(n+1)",20.04d),("descender12","(g+y)",12d)})
        {
            var diagnostics=new List<OoxPdfDiagnostic>();
            var page=Renderer().RenderPagesAsync(NamedFixture($"docx-omml-delimiter-height-{placement}-{kind}"),diagnostics.Add,CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning,DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.Contains(" "+size.ToString("0.##",System.Globalization.CultureInfo.InvariantCulture)+" Tf",page.Content);
            TestAssert.True(diagnostics.Any(d=>d.Id=="DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d=>d.Id!="DOCX_UNSUPPORTED_EQUATION"),
                "Measured height/descender contrasts retain native delimiter painting and authored child sizes.");
            if(placement=="display" && kind!="descender12")
            {
                var font=page.Fonts.Single(f=>f.ResourceName.StartsWith("Eq",StringComparison.Ordinal));
                TestAssert.True(font.Font.TryGetEncodedCid(font.Font.Font.MapCodePoint(0x1D45B),out ushort cid),"Expected the authored n glyph.");
                var operation=System.Text.RegularExpressions.Regex.Match(page.Content,
                    @"1 0 0 1 [-\d.]+ ([-\d.]+) Tm\s*<"+cid.ToString("X4",System.Globalization.CultureInfo.InvariantCulture)+@"> Tj");
                var frame=System.Text.RegularExpressions.Regex.Match(page.Content,@"q\s*1 0 0 1 [-\d.]+ ([-\d.]+) cm");
                TestAssert.True(operation.Success && frame.Success,"Expected the stored math glyph and frame baseline.");
                double baseline=double.Parse(operation.Groups[1].Value,System.Globalization.CultureInfo.InvariantCulture)+
                    double.Parse(frame.Groups[1].Value,System.Globalization.CultureInfo.InvariantCulture);
                TestAssert.True(Math.Abs(baseline-(kind=="literal16"?707.5d:704.74d))<0.1d,
                    "The independently measured Word baseline must not include a larger child's typographic line gap.");
            }
        }
    }

    public static void DocxNativeLiteralDelimitersKeepVisibleCharactersAndEmptySides()
    {
        RequireMathFont();
        foreach(string placement in new[]{"display","inline"})
        foreach((string kind,string meaning) in new[]{("parentheses","(n+1)"),("brackets","[n+1]"),("one-sided","{n+1")})
        {
            var diagnostics=new List<OoxPdfDiagnostic>();
            var page=Renderer().RenderPagesAsync(NamedFixture($"docx-omml-delimiter-{placement}-{kind}"),diagnostics.Add,CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning,DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d=>d.Id=="DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d=>d.Id!="DOCX_UNSUPPORTED_EQUATION"),
                "Qualified literal delimiters retain actual native glyph painting.");
            TestAssert.Equal(0,System.Text.RegularExpressions.Regex.Matches(page.Content," re f").Count);
        }
    }

    public static void DocxNativeRootScriptsRetainMeaningCrampedSizesAndOwnedBars()
    {
        RequireMathFont();
        foreach(string placement in new[]{"display","inline"})
        foreach((string tag,string meaning) in new[]{("sub","xi"),("sup","x2"),("paired","xi2"),
            ("paired-cube","n+1i23"),("descender","xg"),("large20","xi")})
        {
            var diagnostics=new List<OoxPdfDiagnostic>();
            var page=Renderer().RenderPagesAsync(NamedFixture($"docx-omml-root-script-{placement}-{tag}"),diagnostics.Add,CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("√"+meaning,DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.Equal(1,System.Text.RegularExpressions.Regex.Matches(page.Content," re f").Count);
            TestAssert.Contains(tag=="large20"?" 14.52 Tf":" 8.52 Tf",page.Content);
            TestAssert.True(diagnostics.Any(d=>d.Id=="DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d=>d.Id!="DOCX_UNSUPPORTED_EQUATION"),
                "Bounded scripted radicands retain native glyph/script/rule painting.");
        }
    }

    public static void DocxNativeRootFractionsKeepMeaningAndIndependentChildRules()
    {
        RequireMathFont();
        foreach(string placement in new[]{"display","inline"})
        foreach(string kind in new[]{"bar","noBar"})
        foreach(string degree in new[]{"square","cube"})
        {
            var diagnostics=new List<OoxPdfDiagnostic>();
            var page=Renderer().RenderPagesAsync(NamedFixture($"docx-omml-root-fraction-{placement}-{kind}-{degree}"),diagnostics.Add,CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("√n+1k"+(degree=="cube"?"3":""),DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.Equal(kind=="bar"?2:1,System.Text.RegularExpressions.Regex.Matches(page.Content," re f").Count);
            TestAssert.True(diagnostics.Any(d=>d.Id=="DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d=>d.Id!="DOCX_UNSUPPORTED_EQUATION"),
                "A qualified child fraction/stack retains native root painting and its own rule count.");
        }
    }

    public static void DocxNativeRootDegreesPaintLiteralMeaningAndScriptScriptSize()
    {
        RequireMathFont();
        foreach(string placement in new[]{"display","inline"})
        foreach((string tag,string degree) in new[]{("cube","3"),("letter","n"),("expression","n+1"),("large-control","3")})
        {
            var diagnostics=new List<OoxPdfDiagnostic>();
            PdfPage page=Renderer().RenderPagesAsync(NamedFixture($"docx-omml-root-degree-{placement}-{tag}"),diagnostics.Add,CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("√n+1"+degree,DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.Contains(" 6.96 Tf",page.Content);
            TestAssert.Equal(1,System.Text.RegularExpressions.Regex.Matches(page.Content," re f").Count);
            TestAssert.True(diagnostics.Any(d=>d.Id=="DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d=>d.Id!="DOCX_UNSUPPORTED_EQUATION"),
                "A visible degree must be painted along with the owned root and bar.");
        }
    }

    public static void DocxNativeAuthoredRootControlsKeepMeaningSizeAndColor()
    {
        RequireMathFont();
        foreach(string placement in new[]{"display","inline"})
        foreach((string tag,double size) in new[]{("neutral",12d),("small8",8.04d),("large20",20.04d),("color-font",12d),("italic",12d)})
        {
            var diagnostics=new List<OoxPdfDiagnostic>();
            PdfPage page=Renderer().RenderPagesAsync(NamedFixture($"docx-omml-root-control-{placement}-{tag}"),diagnostics.Add,CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("√n+1",DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.Contains(" "+size.ToString("0.##",System.Globalization.CultureInfo.InvariantCulture)+" Tf",page.Content);
            int rule=page.Content.IndexOf(" re f",StringComparison.Ordinal);TestAssert.True(rule>=0,"Expected the authored control's root rule.");
            if(tag=="color-font")
            {
                var colors=System.Text.RegularExpressions.Regex.Matches(page.Content[..rule],@"([-\d.]+) ([-\d.]+) ([-\d.]+) rg");
                TestAssert.True(colors.Count>0 && Math.Abs(double.Parse(colors[^1].Groups[2].Value,System.Globalization.CultureInfo.InvariantCulture)-128d/255d)<0.001d,
                    "Authored control color applies to the rule independently of child text.");
            }
            TestAssert.True(diagnostics.Any(d=>d.Id=="DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d=>d.Id!="DOCX_UNSUPPORTED_EQUATION"),
                "Supported authored controls retain actual native painting.");
        }
    }

    public static void DocxNativeRootControlsRetainInheritedColorAndIndependentChildFaces()
    {
        RequireMathFont();
        foreach(string placement in new[]{"display","inline"})
        foreach((string suffix,string meaning,string family) in new[]{("math-color","n+1","Cambria"),
            ("normal-default","rate","Cambria"),("normal-calibri-color","rate","Calibri"),("normal-arial-color","rate","Arial")})
        {
            var diagnostics=new List<OoxPdfDiagnostic>();
            PdfPage page=Renderer().RenderPagesAsync(NamedFixture($"docx-omml-root-owner-{placement}-{suffix}"),diagnostics.Add,CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("√"+meaning,DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(page.Fonts.Any(f=>f.ResourceName.StartsWith("Eq",StringComparison.Ordinal) &&
                f.Font.Font.FamilyName.Contains(family,StringComparison.OrdinalIgnoreCase)),"The child retains its authored face.");
            int rule=page.Content.IndexOf(" re f",StringComparison.Ordinal);TestAssert.True(rule>=0,"Expected the owned root rule.");
            var colors=System.Text.RegularExpressions.Regex.Matches(page.Content[..rule],@"([-\d.]+) ([-\d.]+) ([-\d.]+) rg");
            TestAssert.True(colors.Count==0 || Enumerable.Range(1,3).All(i=>double.Parse(colors[^1].Groups[i].Value,
                System.Globalization.CultureInfo.InvariantCulture)==0d),"Root control color must remain inherited black independently of colored children.");
            TestAssert.True(diagnostics.Any(d=>d.Id=="DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d=>d.Id!="DOCX_UNSUPPORTED_EQUATION"),
                "Independently owned normal-text children must retain actual native root painting.");
        }
    }

    public static void DocxNativeRadicalsPaintReadableRootsOwnedBarsAndChildSizes()
    {
        RequireMathFont();
        foreach(string placement in new[]{"display","inline"})
        foreach((string shape,string meaning,double size) in new[]{("small8","x",8.04d),("operators12","n+1",12d),
            ("descenders12","g+y",12d),("large20","a+b",20.04d)})
        {
            var diagnostics=new List<OoxPdfDiagnostic>();
            PdfPage page=Renderer().RenderPagesAsync(NamedFixture($"docx-omml-radical-{placement}-{shape}"),diagnostics.Add,CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("√"+meaning,DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.Contains(" re f",page.Content);
            TestAssert.Contains(" "+size.ToString("0.##",System.Globalization.CultureInfo.InvariantCulture)+" Tf",page.Content);
            TestAssert.True(diagnostics.Any(d=>d.Id=="DOCX_APPROXIMATED_EQUATION") && diagnostics.All(d=>d.Id!="DOCX_UNSUPPORTED_EQUATION"),
                "Qualified root boxes must report actual native source painting.");
        }
    }

    public static void DocxNativeStructuredSequencesRetainSourceOrderAndIndependentRules()
    {
        RequireMathFont();
        foreach (string placement in new[] { "display", "inline" })
        foreach ((string pair, string meaning, int rules) in new[]
        {
            ("fraction-script", "y=n+1k+x2+z", 1), ("script-fraction", "y=x2+n+1k+z", 1),
            ("fraction-fraction", "y=n+1k+n+1k+z", 2), ("stack-script", "y=n+1k+x2+z", 0)
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-sequence-{placement}-{pair}"),
                diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.Equal(rules, System.Text.RegularExpressions.Regex.Matches(page.Content, " re f").Count);
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"), "Sequence diagnostics must describe the actual painted structures.");
        }
    }

    public static void DocxNativeMixedScriptRowsPaintLiteralAndScriptMeaning()
    {
        RequireMathFont();
        foreach (string placement in new[] { "display", "inline" })
        foreach (string suffix in new[] { "sub-prefix", "sub-both", "sup-prefix", "sup-both", "sup-size20" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-mixed-script-{placement}-{suffix}"),
                diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(suffix.EndsWith("prefix", StringComparison.Ordinal) ? "y=x2" : "y=x2+z",
                DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"), "Mixed script rows must report actual native source painting.");
        }
    }

    public static void DocxNativeMixedFractionRowsPaintLiteralAtomsAndRetainAuthoredRules()
    {
        RequireMathFont();
        foreach (string placement in new[] { "display", "inline" })
        foreach (string kind in new[] { "bar", "stack" })
        foreach (string tail in new[] { "prefix", "both" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-mixed-fraction-{placement}-{kind}-{tail}"),
                diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(tail == "both" ? "y=n+1k+z" : "y=n+1k",
                DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.Equal(kind == "bar", page.Content.Contains(" re f", StringComparison.Ordinal));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"), "Compound source rows report their actual native painting.");
        }
    }

    public static void DocxNativeFractionScriptBasesRetainNestedMeaningAndAuthoredRules()
    {
        RequireMathFont();
        foreach (string placement in new[] { "display", "inline" })
        foreach (string kind in new[] { "bar", "stack" })
        foreach (string role in new[] { "sub", "sup" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-nested-base-{placement}-{kind}-{role}"),
                diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("n+1k2", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.Equal(kind == "bar", page.Content.Contains(" re f", StringComparison.Ordinal));
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"), "Nested source diagnostics must describe the actual painted structure.");
        }
    }

    public static void DocxNativeNoBarStacksPaintTheirSourceMeaningAndOwnChildFaces()
    {
        RequireMathFont();
        foreach (string placement in new[] { "display", "inline" })
        foreach (string kind in new[] { "math12", "math20", "normal12" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-stack-{placement}-{kind}"),
                diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("n+1k", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(!page.Content.Contains(" re f", StringComparison.Ordinal), "An authored noBar stack must not paint a fraction rule.");
            PdfFontResource child = page.Fonts.First(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal));
            TestAssert.True(child.Font.Font.FamilyName.Contains(kind == "normal12" ? "Calibri" : "Cambria", StringComparison.OrdinalIgnoreCase),
                "A stack retains its source glyph face independently of the parent metric owner.");
            TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"), "Diagnostics must describe the actual painted stack.");
        }
    }

    public static void DocxNativeNoBarDisplayStackRetainsWordBaselineSeparation()
    {
        RequireMathFont();
        PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-stack-display-math12"), null, CancellationToken.None).ToBlockingEnumerable().Single();
        PdfFontResource font = page.Fonts.Single(resource => resource.ResourceName.StartsWith("Eq", StringComparison.Ordinal));
        double Baseline(int codePoint)
        {
            TestAssert.True(font.Font.TryGetEncodedCid(font.Font.Font.MapCodePoint(codePoint), out ushort cid), "Expected an owned source glyph.");
            var operation = System.Text.RegularExpressions.Regex.Match(page.Content,
                @"1 0 0 1 [-\d.]+ ([-\d.]+) Tm\s*<" + cid.ToString("X4", System.Globalization.CultureInfo.InvariantCulture) + @"> Tj");
            TestAssert.True(operation.Success, "Expected the stored child baseline.");
            return double.Parse(operation.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
        }
        TestAssert.True(Math.Abs(Baseline(0x1D45B) - Baseline(0x1D458) - 17.16d) < 0.15d,
            "The independent Word stack keeps n/k baselines 17.16pt apart.");
    }

    public static void DocxNativeSlantedScriptCenteringUsesLogicalAdvanceAndRetainsInk()
    {
        RequireMathFont();
        foreach ((string suffix, double wordX) in new[] { ("sub-default-i", 295.01d), ("sup-default-i", 294.65d) })
        {
            var renderer = new DocxRenderer(null, OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            PdfPage page = renderer.RenderPagesAsync(NamedFixture("docx-omml-styled-owner-" + suffix),
                null, CancellationToken.None).ToBlockingEnumerable().Single();
            PdfFontResource font = page.Fonts.Single(resource => resource.ResourceName.StartsWith("Eq", StringComparison.Ordinal));
            TestAssert.True(font.Font.TryGetEncodedCid(font.Font.Font.MapCodePoint(0x1D465), out ushort cid),
                "Expected the mathematical base's owned CID.");
            var operation = System.Text.RegularExpressions.Regex.Match(page.Content,
                @"1 0 0 1 ([-\d.]+) [-\d.]+ Tm\s*<" + cid.ToString("X4", System.Globalization.CultureInfo.InvariantCulture) + @"> Tj");
            TestAssert.True(operation.Success, "Expected the untransformed mathematical base placement.");
            double actual = double.Parse(operation.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
            var frame = System.Text.RegularExpressions.Regex.Match(page.Content, @"q\s*1 0 0 1 ([-\d.]+) [-\d.]+ cm");
            TestAssert.True(frame.Success, "Expected the source equation's stored frame transform.");
            actual += double.Parse(frame.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
            TestAssert.True(Math.Abs(actual - wordX) < 0.20d,
                $"Word centers the logical script advance: actual{actual:F3}/expected{wordX:F3}; slanted ink width shifts the base by roughly0.75pt.");
            TestAssert.Contains("0.333", page.Content);
        }
    }

    public static void DocxNativeNormalTextStylesSelectAuthoredFacesAndMeasuredMathSlant()
    {
        RequireMathFont();
        foreach (string face in new[] { "calibri", "arial" })
        foreach (string style in new[] { "b", "i", "bi" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-normal-text-style-{face}-{style}"),
                diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("sin x", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            PdfFontResource text = page.Fonts.First(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal));
            TestAssert.Equal(style.Contains('b'), text.Font.Font.Os2.WeightClass >= 600);
            TestAssert.Equal(style.Contains('i'), Math.Abs(text.Font.Font.Post.ItalicAngle) > 0.01d);
            TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "An available normal-text face owns its authored weight and slant.");
        }
        PdfPage synthetic = Renderer().RenderPagesAsync(NamedFixture("docx-omml-normal-text-style-default-i"),
            null, CancellationToken.None).ToBlockingEnumerable().Single();
        TestAssert.Contains("sin x", DocxPageFootnoteNumberingTests.DecodeText(synthetic).Normalize(NormalizationForm.FormKC));
        TestAssert.Contains("0.333", synthetic.Content);
    }

    public static void DocxNativeNormalFractionsRetainParentMetricsAndChildFontMeaning()
    {
        RequireMathFont();
        foreach ((string suffix, string meaning, int resources) in new[]
        {
            ("display-default-normal", "ratetime", 1), ("display-calibri-normal", "ratetime", 1),
            ("inline-arial-normal", "ratetime", 1), ("display-calibri-mixed", "ratex", 2), ("inline-arial-mixed", "ratex", 2)
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-normal-fraction-" + suffix),
                diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.Equal(resources, page.Fonts.Count(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal)));
            TestAssert.Contains(" re f", page.Content);
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Normal/mixed fraction children retain actual native rules, parent metrics and source-face ownership.");
        }
    }

    public static void DocxNativeNormalScriptArgumentsUseTheParentScaleAndOwnTheirTextFace()
    {
        RequireMathFont();
        foreach ((string name, double size, int resources) in new[]
        {
            ("sub-default-default", 8.52d, 1), ("sub-calibri-default", 8.52d, 2),
            ("sup-arial-default", 8.52d, 2), ("sub-calibri-minus1", 6.96d, 2), ("sup-arial-plus1", 12d, 2)
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-normal-script-" + name),
                diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("xmax", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.Contains(" " + size.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture) + " Tf", page.Content);
            TestAssert.Equal(resources, page.Fonts.Count(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal)));
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Normal-text script arguments must retain actual parent/child font and source-role ownership.");
        }
    }

    public static void DocxNativeNormalTextRetainsTextAndMathematicalVariableOwnership()
    {
        RequireMathFont();
        foreach (string placement in new[] { "display", "inline" })
        foreach (string face in new[] { "default", "calibri" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-normal-text-{placement}-{face}-true"),
                diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("sin x", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Normal text and mathematical variables must retain their shared native equation ownership.");
            var resources = page.Fonts.Where(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal)).ToArray();
            TestAssert.Equal(face == "default" ? 1 : 2, resources.Length);
        }
    }

    public static void DocxNativeExplicitFalseNormalTextUsesMathGlyphsAndFace()
    {
        RequireMathFont();
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-normal-text-display-calibri-false"),
            diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        PdfFontResource font = page.Fonts.Single(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal));
        TestAssert.True(font.Font.Font.MapCodePoint(0x1D460) != 0, "Explicit false retains the mathematical italic alphabet.");
        TestAssert.True(font.Font.TryGetEncodedCid(font.Font.Font.MapCodePoint(0x1D460), out _),
            "The math face owns the italic s glyph, rather than the authored normal-text face.");
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
            "An explicit false property is a supported math-mode control.");
    }

    public static void DocxNativeVariantSymbolsRetainTheirDistinctStyledSubsetMappings()
    {
        RequireMathFont();
        foreach ((string style, int[] points) in new[]
        {
            ("i", new[] { 0x1D717, 0x1D719, 0x1D716 }),
            ("b", new[] { 0x1D6DD, 0x1D6DF, 0x1D6DC }),
            ("bi", new[] { 0x1D751, 0x1D753, 0x1D750 })
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-symbol-style-variants-{style}"),
                diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            PdfFontResource resource = page.Fonts.Single(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal));
            foreach (int point in points)
            {
                TestAssert.True(resource.Font.TryGetEncodedCid(resource.Font.Font.MapCodePoint(point), out ushort cid),
                    "A distinct variant glyph must own an encoded CID.");
                TestAssert.Equal(point, resource.Font.UnicodeByCid[cid]);
            }
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Supported variant symbols must report their native painting.");
        }
    }

    public static void DocxNativeGreekStylesRetainLowerUpperAndScriptMeaning()
    {
        RequireMathFont();
        foreach ((string kind, string meaning) in new[] { ("lower", "α+β=γ"), ("upper", "Γ+Θ=Σ"), ("scripts", "αβ2") })
        foreach (string style in new[] { "b", "bi" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-greek-style-{kind}-{style}"),
                diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Styled Greek letters must retain their actual native glyph/subset ownership.");
        }
    }

    public static void DocxNativeExplicitMathStylesPaintTheirSourceMeaningInDisplayAndInlineRows()
    {
        RequireMathFont();
        foreach (string placement in new[] { "display", "inline" })
        foreach (string style in new[] { "b", "bi" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-style-literal-{placement}-12-{style}"),
                diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("Ah+h=x", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Explicit math styles must report actual native painting through the shared box/font path.");
        }
    }

    public static void DocxNativeExplicitMathScriptStylesOwnTheirLetterAndDigitSubsetMappings()
    {
        RequireMathFont();
        foreach ((string style, int x, int i) in new[] { ("b", 0x1D431, 0x1D422), ("bi", 0x1D499, 0x1D48A) })
        {
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-style-scripts-display-12-{style}"),
                null, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("xi2", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            PdfFontResource resource = page.Fonts.Single(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal));
            foreach ((int point, int level) in new[] { (x, 0), (i, 1), (0x1D7D0, 1) })
            {
                ushort glyph = resource.Font.Font.MapCodePoint(point);
                if (level != 0) { TestAssert.True(resource.Font.Font.TryGetMathScriptGlyph(glyph, level, CancellationToken.None, out glyph),
                    "Expected the style's script glyph ownership."); }
                TestAssert.True(resource.Font.TryGetEncodedCid(glyph, out ushort cid), "Styled source glyphs must own a published subset CID.");
                TestAssert.Equal(point, resource.Font.UnicodeByCid[cid]);
            }
        }
    }

    public static void DocxNativeDisplayFractionOperatorGapUsesTheParentMathSize()
    {
        RequireMathFont();
        PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-display-spacing-fraction-child18-parent12-auto240"),
            null, CancellationToken.None).ToBlockingEnumerable().Single();
        PdfFontResource resource = page.Fonts.Single(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal));
        double X(int point)
        {
            TestAssert.True(resource.Font.TryGetEncodedCid(resource.Font.Font.MapCodePoint(point), out ushort cid),
                "Expected an owned ordinary display argument glyph.");
            var operation = System.Text.RegularExpressions.Regex.Match(page.Content,
                @"1 0 0 1 ([-\d.]+) [-\d.]+ Tm\s*<" + cid.ToString("X4", System.Globalization.CultureInfo.InvariantCulture) + @"> Tj");
            TestAssert.True(operation.Success, "Expected stored numerator glyph placement.");
            return double.Parse(operation.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
        }
        TestAssert.True(Math.Abs(X('+') - X(0x1D44E) - 12.60d) < 0.60d,
            "The Word12.60pt transition remains approximate; glyph-owned14.47pt operator spacing exceeds the qualified residual.");
    }

    public static void DocxNativeDisplayFractionParentMetricsRetainWordChildBaselineSeparation()
    {
        RequireMathFont();
        PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-display-spacing-fraction-child18-parent12-auto240"),
            null, CancellationToken.None).ToBlockingEnumerable().Single();
        PdfFontResource resource = page.Fonts.Single(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal));
        double Y(int point)
        {
            TestAssert.True(resource.Font.TryGetEncodedCid(resource.Font.Font.MapCodePoint(point), out ushort cid),
                "Expected an owned display-fraction child glyph.");
            var operation = System.Text.RegularExpressions.Regex.Match(page.Content,
                @"1 0 0 1 [-\d.]+ ([-\d.]+) Tm\s*<" + cid.ToString("X4", System.Globalization.CultureInfo.InvariantCulture) + @"> Tj");
            TestAssert.True(operation.Success, "Expected stored numerator/denominator baselines.");
            return double.Parse(operation.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
        }
        TestAssert.True(Math.Abs(Y(0x1D44E) - Y(0x1D450) - 17.16d) < 0.15d,
            "Word separates enlarged children by17.16pt using parent12 metrics; child-owned25.66pt shifts fail.");
    }

    public static void DocxNativeDisplayAutomaticSpacingPaintsLiteralFractionAndScriptMeaning()
    {
        RequireMathFont();
        foreach ((string kind, string place, string meaning) in new[]
            { ("literal", "first", "α+β=γ"), ("fraction", "first", "a+bc"), ("scripts", "after", "xi2") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture($"docx-omml-display-spacing-{kind}-{place}-auto360"),
                diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(meaning, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Expanded automatic spacing must retain actual native mathematical meaning.");
        }
    }

    public static void DocxNativeDisplaySpacingUsesTheMathFontLineRatherThanTheParentSize()
    {
        RequireMathFont();
        foreach ((string stem, double expected) in new[]
            { ("literal-first", 7.08d), ("literal-child18-parent12", 10.56d) })
        {
            double Tail(int line)
            {
                DocxDocument document = NamedFixture($"docx-omml-display-spacing-{stem}-auto{line}");
                // Inspect actual following-prose placement; source child18/parent12
                // independently distinguishes math-font spacing from parent spacing.
                return Renderer().InspectTextEmission(document).Lines.Last().Segments[0].BaselineY;
            }
            TestAssert.True(Math.Abs(Tail(240) - Tail(360) - expected) < 0.15d,
                "The extra paragraph advance must agree with the independent Word font-line contrast.");
        }
    }

    public static void DocxNativeCompressedDisplayMathMatchesRetainedWordContentAndBaselines()
    {
        RequireMathFont();
        foreach (string kind in new[] { "literal", "fraction" })
        {
            var source = DocxInlineCompositionTests.ReadCompressedDisplayMath(kind, OoxPdfDocxMarkupMode.Final, 120);
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single();
            var math = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true, includeTextTransforms: true,
                honorActualText: false, fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal)).ToArray();
            string meaning = string.Concat(math.Select(show => show.Text)).Normalize(NormalizationForm.FormKC);
            TestAssert.Equal(kind == "literal" ? "α+β=γ" : "a+bc", meaning);
            // Retained Word16 half-spacing controls from rv06-l286; literal
            // and fraction source/PDF identities are pinned in the qualification.
            double[] xs = kind == "literal" ? [280.13d, 290.45d, 302.09d, 313.01d, 325.27d] : [292.01d, 301.73d, 313.37d, 303.05d];
            double[] ys = kind == "literal" ? [77.76d, 77.76d, 77.76d, 77.76d, 77.76d] : [79.10d, 79.10d, 79.10d, 96.26d];
            TestAssert.Equal(xs.Length, math.Length);
            for (int index = 0; index < math.Length; index++)
                TestAssert.True(Math.Abs(math[index].X - xs[index]) < .6d && Math.Abs(page.Height - math[index].Y - ys[index]) < .15d,
                    "Compressed native math retains the existing Word coordinate tolerances: " + kind + "/" + index);
            TestAssert.True(diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION") &&
                diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION"), "Rendered approximate math cannot retain an ignored diagnostic.");
        }
    }

    public static void DocxNativeSignedArgumentSizesPaintTheirSourceOwnedRoles()
    {
        RequireMathFont();
        foreach ((string name, double size) in new[]
            { ("docx-omml-argsize-both-12-minus1", 6.96d), ("docx-omml-argsize-both-12-plus1", 12d),
              ("docx-omml-argsize-both-12-absentval", 8.52d) })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture(name), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains("xi2", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.Contains(" " + size.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture) + " Tf", page.Content);
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION") &&
                diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Supported signed/default argument controls must report their actual native painting.");
        }
    }

    public static void DocxNativeNeutralArgumentPropertiesPaintDefaultScriptRoles()
    {
        RequireMathFont();
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-script-scale-arg0"), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        TestAssert.Contains("xi2", DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
        TestAssert.Contains(" 8.52 Tf", page.Content);
        TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION"),
            "Explicit neutral argument size must paint the default source script roles.");
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
            "Neutral properties cannot report ignored mathematics.");
    }

    public static void DocxNativeDisplayMathRetainsMeaningAndReportsPaintedContent()
    {
        RequireMathFont();
        DocxDocument document = Fixture("literal", "after");
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage page = Renderer().RenderPagesAsync(document, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        string text = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
        TestAssert.Contains("α+β=γ", text);
        TestAssert.Contains("Before formula:", text);
        TestAssert.Contains("Following prose.", text);
        TestAssert.True(page.Fonts.Any(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal)), "Native math must own an embedded font resource.");
        TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION" && diagnostic.PartName == "/word/document.xml"), "Painted math must be reported as approximate with source provenance.");
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"), "A fully painted source part must not report ignored mathematics.");
    }

    public static void DocxNativeMathUnsupportedStructuredRowsKeepTheirFallback()
    {
        RequireMathFont();
        DocxDocument source = Fixture("fraction", "inline");
        DocxParagraph paragraph = source.Paragraphs[0];
        DocxEquation equation = paragraph.Equations[0];
        DocxMathFraction fraction = (DocxMathFraction)equation.Content.Children[0];
        DocxParagraph unsupported = paragraph with { Equations = [equation with
        { Content = new([fraction with { Numerator = new([fraction]) }]) }] };
        DocxDocument document = source with { BodyElements = source.BodyElements.Select(element =>
            element is DocxParagraphElement p && ReferenceEquals(p.Paragraph, paragraph) ? new DocxParagraphElement(unsupported) : element).ToArray() };
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage page = Renderer().RenderPagesAsync(document, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        TestAssert.True(!page.Fonts.Any(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal)), "Unsupported math must not publish unused equation fonts.");
        TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_UNSUPPORTED_EQUATION" && diagnostic.Fallback == "Ignored"), "Unsupported structures retain an explicit ignored fallback.");
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_APPROXIMATED_EQUATION"), "Unpainted mathematics cannot claim native rendering.");
    }

    public static void DocxNativeInlineFractionPreservesSourceRolesAlongsideProse()
    {
        RequireMathFont();
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage page = Renderer().RenderPagesAsync(Fixture("fraction", "inline"), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        string text = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
        TestAssert.Contains("a+bc", text);
        TestAssert.Contains("Before formula:", text);
        TestAssert.Contains("Following prose.", text);
        TestAssert.Contains(" 8.52 Tf", page.Content);
        TestAssert.Contains(" re f", page.Content);
        TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION"),
            "A painted inline fraction must report actual native approximate rendering.");
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
            "Painted numerator/denominator/rule cannot report ignored mathematics.");
    }

    public static void DocxNativeInlineFractionChildSizesDoNotTakeOwnershipOfParentShifts()
    {
        RequireMathFont();
        DocxDocument document = NamedFixture("docx-omml-inline-fraction-tall18");
        DocxEquation equation = document.Paragraphs[0].Equations[0];
        TestAssert.True(equation.ParentFontSize is { } parent && Math.Abs(parent - 12d) < 1e-9,
            "The source paragraph owns the parent math metric size independently of18pt child formatting.");
        PdfPage page = Renderer().RenderPagesAsync(document, null, CancellationToken.None).ToBlockingEnumerable().Single();
        PdfFontResource resource = page.Fonts.Single(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal));
        double Y(int point)
        {
            TestAssert.True(resource.Font.Font.TryGetMathScriptGlyph(resource.Font.Font.MapCodePoint(point), 1,
                CancellationToken.None, out ushort glyph), "Expected a script-style argument glyph.");
            TestAssert.True(resource.Font.TryGetEncodedCid(glyph, out ushort cid), "Expected an owned fraction subset CID.");
            var operation = System.Text.RegularExpressions.Regex.Match(page.Content,
                @"1 0 0 1 [-\d.]+ ([-\d.]+) Tm\s*<" + cid.ToString("X4", System.Globalization.CultureInfo.InvariantCulture) + @"> Tj");
            TestAssert.True(operation.Success, "Expected a stored child baseline.");
            return double.Parse(operation.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
        }
        TestAssert.True(Math.Abs(Y(0x1D44E) - Y(0x1D450) - 13.08d) < 0.15d,
            "The independently measured parent shifts separate tall child baselines by13.08pt; child-owned19.60pt spacing fails.");
    }

    public static void DocxNativeInlineScriptsPreserveMeaningAlongsideSourceOwnedProse()
    {
        RequireMathFont();
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage page = Renderer().RenderPagesAsync(Fixture("scripts", "inline"), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        string text = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
        TestAssert.Contains("xi2", text);
        TestAssert.Contains("Before formula:", text);
        TestAssert.Contains("Following prose.", text);
        TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION"),
            "Supported inline script roles must report native approximate painting.");
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
            "Painted inline scripts cannot report ignored mathematics.");
    }

    public static void DocxNativeInlineScriptsWrapFollowingProseAndRetainOverwideFallback()
    {
        RequireMathFont();
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage fitting = Renderer().RenderPagesAsync(NamedFixture("docx-omml-inline-script-wrap110"), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        string text = DocxPageFootnoteNumberingTests.DecodeText(fitting).Normalize(NormalizationForm.FormKC);
        TestAssert.Contains("xi2", text);
        TestAssert.Contains("after formula.", text);
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
            "Following-prose wrapping must share the same script source owner.");
        diagnostics.Clear();
        var narrow = NamedFixture("docx-omml-inline-script-overwide30");
        PdfPage retained = Renderer().RenderPagesAsync(narrow, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        TestAssert.Contains("xi2", DocxPageFootnoteNumberingTests.DecodeText(retained).Normalize(NormalizationForm.FormKC));
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
            "Emergency word breaks retain a formula that now fits its source line; Word also preserves this equation.");
        diagnostics.Clear();
        double right = narrow.PageWidthPoints - narrow.MarginLeftPoints - 8d;
        var unfit = narrow with { MarginRightPoints = right,
            PageSettings = narrow.PageSettings with { MarginRightValue = (right * 20d).ToString(System.Globalization.CultureInfo.InvariantCulture) } };
        var overwide = Renderer().RenderPagesAsync(unfit, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().ToArray();
        TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_UNSUPPORTED_EQUATION"),
            "A formula wider than every available line retains its whole-equation fallback.");
        TestAssert.True(overwide.All(page => !page.Fonts.Any(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal))),
            "Fallback output cannot publish an unused mathematical subset.");
    }

    public static void DocxNativeInlineScriptFrameKeepsFollowingProseWithinItsAdmittedBody()
    {
        RequireMathFont();
        DocxDocument document = NamedFixture("docx-omml-inline-script-boundary140");
        DocxRenderer renderer = Renderer();
        PdfPage page = renderer.RenderPagesAsync(document, null, CancellationToken.None).ToBlockingEnumerable().Single();
        string text = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
        TestAssert.Contains("xi2", text);
        TestAssert.Contains("Following prose.", text);
        var tail = renderer.InspectTextEmission(document).Lines.Last(line => line.SourceBlockIndex == 8);
        TestAssert.True(tail.Segments.All(segment => segment.BaselineY >= document.MarginBottomPoints),
            "The shared inline script frame must keep its following prose within the admitted source body.");
    }

    public static void DocxNativeDisplayScriptsPaintDistinctBaseAndScriptRoles()
    {
        RequireMathFont();
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage page = Renderer().RenderPagesAsync(Fixture("scripts", "after"), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        string text = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
        TestAssert.Contains("xi2", text);
        TestAssert.Contains("Following prose.", text);
        TestAssert.Contains(" 8.52 Tf", page.Content);
        TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION"),
            "Painted source roles and script-style glyphs must report native approximate math.");
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
            "A fully painted display script cannot report ignored source content.");
    }

    public static void DocxNativeDisplayScriptsOwnTheirSelectedVariantSubsetMappings()
    {
        RequireMathFont();
        PdfPage page = Renderer().RenderPagesAsync(Fixture("scripts", "after"), null, CancellationToken.None).ToBlockingEnumerable().Single();
        PdfFontResource resource = page.Fonts.Single(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal));
        foreach (int point in new[] { 0x1D456, (int)'2' })
        {
            ushort normal = resource.Font.Font.MapCodePoint(point);
            TestAssert.True(resource.Font.Font.TryGetMathScriptGlyph(normal, 1, CancellationToken.None, out ushort chosen),
                "Native script roles must resolve their source font's script-style glyph.");
            TestAssert.True(resource.Font.TryGetEncodedCid(chosen, out ushort cid), "The selected variant must own a published subset CID.");
            TestAssert.Equal(point, resource.Font.UnicodeByCid[cid]);
        }
    }

    public static void DocxNativeDisplayIndividualScriptsRetainTheirDistinctMeaning()
    {
        RequireMathFont();
        foreach ((string name, string expected) in new[] { ("docx-omml-script-sub12", "xi"), ("docx-omml-script-sup12", "x2") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = Renderer().RenderPagesAsync(NamedFixture(name), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
            TestAssert.Contains(expected, DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC));
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION"),
                "Single source-script roles must report their actual native painting.");
        }
    }

    public static void DocxNativeDisplayScriptFrameAdmitsItsFollowingProseAtTheBodyBoundary()
    {
        RequireMathFont();
        DocxDocument document = NamedFixture("docx-omml-script-boundary12");
        DocxRenderer renderer = Renderer();
        PdfPage page = renderer.RenderPagesAsync(document, null, CancellationToken.None).ToBlockingEnumerable().Single();
        string text = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
        TestAssert.Contains("xi2", text);
        TestAssert.Contains("Following prose.", text);
        var tail = renderer.InspectTextEmission(document).Lines.Last(line => line.SourceBlockIndex == 7);
        TestAssert.True(tail.Segments.All(segment => segment.BaselineY >= document.MarginBottomPoints),
            "The shared script frame must admit following prose without crossing the source body boundary.");
    }

    public static void DocxNativeDisplayDescenderScriptUsesGlyphRatherThanBoxDropMinimum()
    {
        RequireMathFont();
        PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-script-descender12"), null, CancellationToken.None).ToBlockingEnumerable().Single();
        PdfFontResource resource = page.Fonts.Single(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal));
        ushort original = resource.Font.Font.MapCodePoint(0x1D456);
        TestAssert.True(resource.Font.Font.TryGetMathScriptGlyph(original, 1, CancellationToken.None, out ushort script), "Expected script-style i.");
        TestAssert.True(resource.Font.TryGetEncodedCid(script, out ushort cid), "Expected an owned script subset CID.");
        string code = cid.ToString("X4", System.Globalization.CultureInfo.InvariantCulture);
        var operation = System.Text.RegularExpressions.Regex.Match(page.Content,
            @"1 0 0 1 [-\d.]+ ([-\d.]+) Tm\s*<" + code + @"> Tj");
        TestAssert.True(operation.Success, "The native script must retain a stored relative baseline.");
        double baseline = double.Parse(operation.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
        TestAssert.True(baseline >= -3.3d,
            "The Word-backed descender control cannot receive the extra composed-box drop (old baseline below -4.4pt).");
    }

    public static void DocxNativeDisplayMathCornerKernMovesTheScriptToItsMeasuredOfficeGap()
    {
        RequireMathFont();
        PdfPage page = Renderer().RenderPagesAsync(NamedFixture("docx-omml-kern-y-sub"), null, CancellationToken.None).ToBlockingEnumerable().Single();
        PdfFontResource resource = page.Fonts.Single(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal));
        ushort basis = resource.Font.Font.MapCodePoint(0x1D466);
        TestAssert.True(resource.Font.Font.TryGetMathScriptGlyph(resource.Font.Font.MapCodePoint(0x1D456), 1,
            CancellationToken.None, out ushort script), "Expected script-style i.");
        TestAssert.True(resource.Font.TryGetEncodedCid(basis, out ushort baseCid), "The base must own a published subset CID.");
        TestAssert.True(resource.Font.TryGetEncodedCid(script, out ushort scriptCid), "The script must own a published subset CID.");
        double X(ushort cid)
        {
            string code = cid.ToString("X4", System.Globalization.CultureInfo.InvariantCulture);
            var operation = System.Text.RegularExpressions.Regex.Match(page.Content,
                @"1 0 0 1 ([-\d.]+) [-\d.]+ Tm\s*<" + code + @"> Tj");
            TestAssert.True(operation.Success, "Expected a stored source glyph position.");
            return double.Parse(operation.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
        }
        TestAssert.True(Math.Abs(X(scriptCid) - X(baseCid) - 6.36d) < 0.15d,
            "The independently measured Word gap is6.36pt; the unkerned6.71pt and minimum-sum5.66pt placements fail this contrast.");
    }

    public static void DocxNativeDisplayFractionPaintsDistinctSourceRolesAndStoredRule()
    {
        RequireMathFont();
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage page = Renderer().RenderPagesAsync(Fixture("fraction", "after"), diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        string text = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
        TestAssert.Contains("a+bc", text);
        TestAssert.Contains("Following prose.", text);
        TestAssert.Contains(" re f", page.Content);
        TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION"),
            "Painted numerator, denominator and rule must report approximate native rendering.");
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
            "A fully painted display fraction cannot report ignored source content.");
    }

    public static void DocxBuiltInMathFallbackKeepsNativeFractionAndProseFaces()
    {
        const string fixture = "docx-omml-fraction-after";
        const string requestedMath = "Cambria Math";
        const string plainFamily = "DejaVu Sans";
        const string mathFamily = "DejaVu Math TeX Gyre";
        const string unsupported = "DOCX_UNSUPPORTED_EQUATION";
        const string approximated = "DOCX_APPROXIMATED_EQUATION";

        string directory = Directory.CreateTempSubdirectory("docx-math-fonts-").FullName;
        byte[] plainFont = File.ReadAllBytes(TestFixtures.PublicCasePath("PortableFonts/DejaVuSans.ttf"));
        TestFixtures.HideMathTable(plainFont);
        File.WriteAllBytes(Path.Combine(directory, "DejaVuSans.ttf"), plainFont);
        File.Copy(TestFixtures.PublicCasePath("PortableFonts/DejaVuMathTeXGyre.ttf"),
            Path.Combine(directory, "DejaVuMathTeXGyre.ttf"));

        using var resolver = new WindowsFontResolver(directory);
        var plain = resolver.Resolve(new FontRequest(requestedMath));
        var math = resolver.Resolve(new FontRequest(mathFamily));
        TestAssert.True(plain.IsFallback && plain.FamilyName == plainFamily && !plain.HasMathTable,
            "An ordinary missing-family request uses the prose-only face.");
        TestAssert.True(!math.IsFallback && math.HasMathTable, "The controlled directory includes an exact math face.");
        var custom = new DocxTests.SingleResolutionFontResolver(plain);

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var source = DocxInlineCompositionTests.ReadMutation(fixture, mode, false, false);
            TestAssert.Equal(requestedMath, source.Settings.MathFontFamily);
            var explicitlyResolved = DocxInlineCompositionTests.ReadMutation(fixture, mode, false, false, (xml, w, m) =>
            {
                foreach (var fonts in xml.Descendants(m + "r").SelectMany(run => run.Descendants(w + "rFonts")))
                {
                    fonts.SetAttributeValue(w + "ascii", mathFamily);
                    fonts.SetAttributeValue(w + "hAnsi", mathFamily);
                }
            });
            explicitlyResolved = explicitlyResolved with { Settings = explicitlyResolved.Settings with { MathFontFamily = mathFamily } };

            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var diagnostics = new List<OoxPdfDiagnostic>();
            var actual = Render(resolver, source);
            TestAssert.True(diagnostics.Any(item => item.Id == approximated) && diagnostics.All(item => item.Id != unsupported),
                "The built-in resolver retains native paint for the fraction.");
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(actual, usePageCoordinates: true, honorActualText: false).ToArray();
            TestAssert.Equal("a+bc", string.Concat(shows.Where(show => show.Font.Font.FamilyName == mathFamily)
                .Select(show => show.Text)).Normalize(NormalizationForm.FormKC).Trim());
            string prose = string.Concat(shows.Where(show => show.Font.Font.FamilyName == plainFamily).Select(show => show.Text));
            TestAssert.Contains("Before formula:", prose);
            TestAssert.Contains("Following prose.", prose);
            TestAssert.Contains(" re f", actual.Content);

            diagnostics.Clear();
            var control = Render(resolver, explicitlyResolved);
            TestAssert.Equal(control.Content, actual.Content);

            diagnostics.Clear();
            var customPage = Render(custom, source);
            TestAssert.True(diagnostics.Any(item => item.Id == unsupported) && diagnostics.All(item => item.Id != approximated),
                "A custom resolver that supplies only the ordinary face retains its fallback.");
            TestAssert.Contains("Following prose.", DocxPageFootnoteNumberingTests.DecodeText(customPage));

            PdfPage Render(IFontResolver fontResolver, DocxDocument document) =>
                new DocxRenderer(fontResolver, mode, geometry).RenderPagesAsync(document, diagnostics.Add, default)
                    .ToBlockingEnumerable().Single();
        }
    }

    public static void DocxNativeDisplayFractionUsesItsFullFrameBeforeFollowingProseTurnsPage()
    {
        RequireMathFont();
        DocxDocument document = NamedFixture("docx-omml-display-fraction-boundary12");
        PdfPage[] pages = Renderer().RenderPagesAsync(document, null, CancellationToken.None).ToBlockingEnumerable().ToArray();
        TestAssert.Equal(2, pages.Length);
        string first = DocxPageFootnoteNumberingTests.DecodeText(pages[0]).Normalize(NormalizationForm.FormKC);
        string second = DocxPageFootnoteNumberingTests.DecodeText(pages[1]).Normalize(NormalizationForm.FormKC);
        TestAssert.Contains("a+bc", first);
        TestAssert.True(!first.Contains("Following prose.", StringComparison.Ordinal),
            "Fraction ink, font leading and denominator must consume one complete frame before following prose is admitted.");
        TestAssert.Contains("Following prose.", second);
    }

    public static void DocxNativeInlineMathRetainsLiteralMeaningAndSharedProseBaseline()
    {
        RequireMathFont();
        DocxDocument document = Fixture("literal", "inline");
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage page = Renderer().RenderPagesAsync(document, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        string text = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
        TestAssert.Contains("α+β=γ", text);
        TestAssert.Contains("Before formula:", text);
        TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION"), "Fitting inline content must report native approximate painting.");
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"), "Painted inline content cannot report ignored math.");
    }

    public static void DocxNativeInlineMathMovesFollowingProsePastItsMeasuredBox()
    {
        RequireMathFont();
        DocxDocument document = NamedFixture("docx-omml-inline-middle12");
        DocxRenderer renderer = Renderer();
        PdfPage page = renderer.RenderPagesAsync(document, null, CancellationToken.None).ToBlockingEnumerable().Single();
        string text = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
        TestAssert.Contains("α+β=γ", text);
        TestAssert.Contains(" after formula.", text);
        var segments = renderer.InspectTextEmission(document).Lines[0].Segments;
        double begin = segments[0].X;
        TestAssert.True(segments.Where(segment => !segment.IsTerminalLineSpace).Max(segment => segment.X) > begin + 120d,
            "Prose after a source-owned formula must move beyond its mathematical box.");
        TestAssert.True(segments.Where(segment => segment.IsTerminalLineSpace).All(segment => segment.X > begin + 200d),
            "The paragraph terminal cannot overlap inline mathematical content or following prose.");
    }

    public static void DocxNativeInlineMathOverfullLiteralBreaksAtItsOperator()
    {
        RequireMathFont();
        var diagnostics = new List<OoxPdfDiagnostic>();
        var document = NamedFixture("docx-omml-inline-overfull12");
        PdfPage page = Renderer().RenderPagesAsync(document, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        string text = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
        TestAssert.True(new[] { "α", "+", "β", "=", "γ" }.All(text.Contains), "Operator breaking must preserve every authored mathematical glyph.");
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"), "Supported literal breaking cannot report ignored math.");
        TestAssert.Equal(2, Renderer().InspectLayout(document).Pages.Single().Items.Count(item => item.Kind == "TextLine" && item.SourceBlockIndex == 0));
    }

    public static void DocxNativeInlineMathWrapsFollowingProseWithoutLosingItsSourceBoundary()
    {
        RequireMathFont();
        DocxDocument document = NamedFixture("docx-omml-wrap-middle140");
        var diagnostics = new List<OoxPdfDiagnostic>();
        DocxRenderer renderer = Renderer();
        PdfPage page = renderer.RenderPagesAsync(document, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        string text = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
        TestAssert.Contains("α+β=γ", text);
        TestAssert.Contains("after formula.", text);
        TestAssert.Contains("Following prose.", text);
        TestAssert.True(!text.Contains('\u200B'), "Layout markers cannot leak into emitted prose.");
        var lines = renderer.InspectTextEmission(document).Lines.Where(line => line.SourceBlockIndex == 0).ToArray();
        TestAssert.Equal(2, lines.Length);
        TestAssert.True(lines[0].Segments[0].BaselineY > lines[1].Segments[0].BaselineY,
            "Following prose must own a subsequent line, preserving the mathematical source position.");
        TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_APPROXIMATED_EQUATION"),
            "A fitting formula remains painted when only its following prose requires wrapping.");
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION"),
            "Supported prose wrapping cannot claim ignored mathematical content.");
    }

    public static void DocxNativeInlineMathWrapsBeginningAndLongTailProseWithoutChangingSourceText()
    {
        RequireMathFont();
        foreach (string name in new[] { "docx-omml-prosewrap-begin90", "docx-omml-prosewrap-long140" })
        {
            DocxDocument document = NamedFixture(name);
            DocxRenderer renderer = Renderer();
            PdfPage page = renderer.RenderPagesAsync(document, null, CancellationToken.None).ToBlockingEnumerable().Single();
            string text = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
            TestAssert.Contains("α+β=γ", text);
            TestAssert.Contains("Following prose.", text);
            string prose = string.Concat(document.Paragraphs[0].Runs.Select(run => run.Text));
            TestAssert.True(prose.Split(' ', StringSplitOptions.RemoveEmptyEntries).All(word => text.Contains(word, StringComparison.Ordinal)),
                "Every following prose word must survive source-owned formula wrapping.");
            var lines = renderer.InspectTextEmission(document).Lines.Where(line => line.SourceBlockIndex == 0).ToArray();
            TestAssert.True(lines.Length >= 2, "The mathematical box must participate in following-prose line breaking.");
        }
    }

    public static void DocxNativeMathSettingsAndExplicitRunFacesRemainDistinct()
    {
        DocxDocument document = Fixture("literal", "after");
        TestAssert.Equal("Cambria Math", document.Settings.MathFontFamily);
        DocxEquation equation = document.Paragraphs.Single(paragraph => paragraph.Equations.Count != 0).Equations.Single();
        TestAssert.True(equation.Content.Children.Cast<DocxMathRun>().All(run => run.ExplicitFontFamily == "Cambria Math"), "Authored math faces must remain separate from inherited prose faces.");
    }

    public static void DocxNativeMathUsesItsOccupiedBodyFrameBeforeFollowingProseTurnsPage()
    {
        RequireMathFont();
        string input = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "docx-omml-display-boundary12.docx"));
        DocxDocument document = DocxTests.ReadDocx(input, OoxPdfDocxMarkupMode.Final);
        PdfPage[] pages = Renderer().RenderPagesAsync(document, null, CancellationToken.None).ToBlockingEnumerable().ToArray();
        TestAssert.Equal(2, pages.Length);
        string first = DocxPageFootnoteNumberingTests.DecodeText(pages[0]).Normalize(NormalizationForm.FormKC);
        string second = DocxPageFootnoteNumberingTests.DecodeText(pages[1]).Normalize(NormalizationForm.FormKC);
        TestAssert.Contains("α+β=γ", first);
        TestAssert.True(!first.Contains("Following prose.", StringComparison.Ordinal), "The following paragraph must turn at the source body boundary.");
        TestAssert.Contains("Following prose.", second);
    }

    public static void DocxNativeMathMissingFontsAndUnqualifiedFormattingRetainIgnoredDiagnostics()
    {
        DocxDocument document = Fixture("literal", "after");
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage page = new DocxRenderer(new MapFontResolver([], "Unavailable"), OoxPdfDocxMarkupMode.Final,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).RenderPagesAsync(document, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
        TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_UNSUPPORTED_EQUATION"), "Unavailable math fonts retain ignored-source diagnostics.");
        TestAssert.True(!page.Fonts.Any(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal)), "A missing math face cannot claim embedded equation output.");
        DocxParagraph paragraph = document.Paragraphs.Single(value => value.Equations.Count != 0);
        TestAssert.NotNull(DocxMathParagraphPolicy.GetStandaloneRow(paragraph));
        TestAssert.True(DocxMathParagraphPolicy.GetStandaloneRow(paragraph with
        { Spacing = paragraph.Spacing with { LineValue = "480", LineRuleValue = "exact" } }) is null,
            "Unqualified explicit math line rules must keep their existing fallback.");
        TestAssert.True(DocxMathParagraphPolicy.GetStandaloneRow(paragraph with
        { InlineReferences = [new DocxInlineReference(DocxRelatedStoryKind.Footnote, "1", null, "1", 0, 0, 0)] }) is null,
            "References require their own semantic owner before math painting is admitted.");
    }

    private static DocxRenderer Renderer() => new(null, OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
    private static DocxDocument Fixture(string kind, string placement) => DocxTests.ReadDocx(Path.GetFullPath(
        Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", $"docx-omml-{kind}-{placement}.docx")), OoxPdfDocxMarkupMode.Final);
    private static DocxDocument NamedFixture(string name) => DocxTests.ReadDocx(Path.GetFullPath(
        Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", name + ".docx")), OoxPdfDocxMarkupMode.Final);
    private static void RequireMathFont()
    {
        if (!File.Exists(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "cambria.ttc")))
            TestAssert.Skip("Installed Cambria Math is required for this native rendering control.");
    }
}
