using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static class PptxBreakCompositionTests
{
    public static void PptxManualBreaksKeepAnchoredTextboxContent()
    {
        foreach (var (anchor, autofit) in new[] { ("b", false), ("ctr", false), ("t", true), ("b", true) })
            CheckPair(table: false, anchor, autofit, "ordinary");
    }

    public static void PptxManualBreaksKeepAnchoredTableContent()
    {
        foreach (string anchor in new[] { "b", "ctr" })
            CheckPair(table: true, anchor, autofit: true, "ordinary");
    }

    public static void PptxManualBreaksKeepBlankAndSplitRunFrames()
    {
        foreach (bool table in new[] { false, true })
        foreach (string variant in new[] { "crlf", "split", "blank", "mixed-size" })
            CheckPair(table, "b", autofit: false, variant);
    }

    public static void PptxManualBreaksPreserveAuthoredCrops()
    {
        foreach (bool table in new[] { false, true })
        {
            PdfPage element = Render(table, "b", autofit: false, "ordinary", literal: false, height: 24);
            PdfPage literal = Render(table, "b", autofit: false, "ordinary", literal: true, height: 24);
            TestAssert.Equal(element.Content, literal.Content);
            TestAssert.Equal("Alpha", string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(literal)
                .Select(show => show.Text)));
        }
    }

    public static void PptxBottomAnchorKeepsDescendersInsideFixedLineSpacingClip()
    {
        foreach (string spacing in new[] { "fixed-prose", "natural-prose" })
        {
            PdfPage top = Render(table: false, "t", autofit: true, spacing, literal: false, height: 96);
            PdfPage bottom = Render(table: false, "b", autofit: true, spacing, literal: false, height: 96);
            PdfRectangle frame = new(72, 372, 288, 96);
            var topInk = PortableRenderingTests.ReadPaintedSourceLabel(top, "Alpha Beta Gamma", requiredClip: frame);
            var bottomInk = PortableRenderingTests.ReadPaintedSourceLabel(bottom, "Alpha Beta Gamma", requiredClip: frame);
            TestAssert.Equal(14, bottomInk.Count);
            TestAssert.True(bottomInk.All(glyph => glyph.Size == 24d),
                "Bottom alignment preserves the authored font size.");
            TestAssert.True(topInk[0].Origin.Y - bottomInk[0].Origin.Y > 60d,
                "Bottom alignment still places the fitting line near the bottom of the same clip.");
        }
    }

    public static void PptxCompactTableLinesPaintAllAdmittedGlyphs()
    {
        const double rowTop = 468d;
        PdfPage page = Render(table: true, "t", autofit: false, "compact", literal: false, height: 24, clip: false);
        var lines = PortableRenderingTests.ReadPaintedSourceLabels(page, ["AVAg", "AVAq"]);
        TestAssert.True(Math.Abs(lines[0][0].Origin.Y - lines[1][0].Origin.Y - 16d) < .002d,
            "The compact grid keeps both baselines 16 pt apart.");
        TestAssert.True(lines[0].Any(glyph => glyph.Ink.Y + glyph.Ink.Height > rowTop),
            "An admitted capital may paint above the implicit row clip.");
        TestAssert.True(lines[1].Any(glyph => glyph.Ink.Y < rowTop - 32d),
            "The second line keeps its descender at the lower row edge.");

        PdfPage clipped = Render(table: true, "t", autofit: false, "compact", literal: false, height: 24);
        TestAssert.Equal("AVAg", string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(clipped).Select(show => show.Text)));
    }

    public static void PptxImplicitTableClipKeepsInkOfTheAdmittedDownwardShift()
    {
        PdfPage shifted = Render(table: true, "t", autofit: false, "shifted", literal: false, height: 24, clip: false);
        PdfPage clipped = Render(table: true, "t", autofit: false, "shifted", literal: false, height: 24);
        PdfPage unshifted = Render(table: true, "t", autofit: false, "unshifted", literal: false, height: 24, clip: false);
        PdfRectangle row = ReadLetterClip(unshifted);
        TestAssert.Equal(row, ReadLetterClip(shifted));
        PdfRectangle authoredRow = ReadLetterClip(clipped);
        TestAssert.True(Math.Abs(authoredRow.Y - 444d) < .002d && Math.Abs(authoredRow.Height - 24d) < .002d,
            "The explicit clip keeps the declared 24 pt row.");

        var letter = PortableRenderingTests.ReadPaintedSourceLabel(shifted, "H", requiredClip: row).Single();
        var original = PortableRenderingTests.ReadPaintedSourceLabel(unshifted, "H", requiredClip: row).Single();
        TestAssert.Equal(original, letter);
        var glyph = PortableRenderingTests.ReadPaintedSourceLabel(shifted, "g").Single();
        TestAssert.True(glyph.Ink.Y < row.Y, "The lowered descender paints beyond the unchanged cell clip.");
        TestAssert.Throws<InvalidOperationException>(() => PortableRenderingTests.ReadPaintedSourceLabel(clipped, "g"));
        PortableRenderingTests.ReadPaintedSourceLabel(unshifted, "Hg", requiredClip: row);

        static PdfRectangle ReadLetterClip(PdfPage page) => DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
            .Single(frame => DocxCommentsTests.ReadEmbeddedGlyphTextShows(new PdfPage(page.Width, page.Height, frame.Block, page.Fonts))
                .Any(show => show.Text.Contains('H'))).Clip;
    }

    public static void PptxImplicitTableClipKeepsAdmittedListMarkerInk()
    {
        PdfPage control = Render(table: true, "t", autofit: false, "list-marker", literal: false, height: 24, clip: false);
        PdfRectangle row = DocxNoteClippingTests.ReadPhysicalPaintFrames(control)
            .Single(frame => DocxCommentsTests.ReadEmbeddedGlyphTextShows(new PdfPage(control.Width, control.Height, frame.Block, control.Fonts))
                .Any(show => show.Text == "Hg")).Clip;
        var body = PortableRenderingTests.ReadPaintedSourceLabel(control, "Hg", requiredClip: row);
        foreach (var (label, size, marker) in new[]
        {
            ("•", 300000, """<a:buChar char="•"/>"""),
            ("1.", 200000, """<a:buAutoNum type="arabicPeriod"/>""")
        })
        {
            string bullet = $"""<a:buSzPct val="{size}"/><a:buFont typeface="DejaVu Sans"/>{marker}""";
            PdfPage page = Render(table: true, "t", autofit: false, "list-marker", literal: false, height: 24, clip: false,
                bullet: bullet);
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, label);
            TestAssert.True(glyphs.Any(glyph => glyph.Ink.Y + glyph.Ink.Height > row.Y + row.Height),
                "The admitted list marker paints above its row.");
            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(page, "Hg", requiredClip: row).SequenceEqual(body),
                "The body keeps its baseline and cell clip.");
            PdfPage clipped = Render(table: true, "t", autofit: false, "list-marker", literal: false, height: 24, bullet: bullet);
            TestAssert.Throws<InvalidOperationException>(() => PortableRenderingTests.ReadPaintedSourceLabel(clipped, label));
        }
    }

    public static void PptxTableTabStopsKeepWordsAndReservedLines()
    {
        foreach (var (stop, expectedAdvance) in new (int?, double)[] { (null, 48d), (58, 24d), (30, 0d) })
        {
            PdfPage page = Render(table: true, "t", autofit: false, "tab", literal: false, height: 24, clip: false,
                width: 75, defaultTabSize: stop);
            var words = PortableRenderingTests.ReadPaintedSourceLabels(page, ["AA", "BBB"]);
            TestAssert.True(Math.Abs(words[0][0].Origin.Y - words[1][0].Origin.Y - expectedAdvance) < .002d,
                "The row admits the word at the baseline selected by tab layout.");
            double expectedX = expectedAdvance == 0d ? 102d : 72d;
            TestAssert.True(Math.Abs(words[1][0].Origin.X - expectedX) < .002d,
                "A fitting tab field uses its stop and a wrapped word starts at the left edge.");
        }
    }

    private static void CheckPair(bool table, string anchor, bool autofit, string variant)
    {
        double height = variant == "ordinary" ? 96 : 224;
        PdfPage element = Render(table, anchor, autofit, variant, literal: false, height);
        PdfPage literal = Render(table, anchor, autofit, variant, literal: true, height);
        var baselines = new List<double>();
        foreach (string word in new[] { "Alpha", "Beta", "Gamma" })
        {
            var expected = PortableRenderingTests.ReadPaintedSourceLabel(element, word);
            var actual = PortableRenderingTests.ReadPaintedSourceLabel(literal, word);
            baselines.Add(expected[0].Origin.Y);
            TestAssert.Equal(expected.Count, actual.Count);
            for (int i = 0; i < actual.Count; i++)
                TestAssert.True(System.Numerics.Vector2.Distance(expected[i].Origin, actual[i].Origin) < .002f &&
                    Math.Abs(expected[i].Size - actual[i].Size) < .001d,
                    "Equivalent breaks retain every source glyph's size and anchor: " + word);
        }

        if (variant == "mixed-size")
        {
            TestAssert.True(baselines[0] > baselines[1] && baselines[1] > baselines[2],
                "Mixed-size spans retain three separate lines in source order.");
        }
        else
        {
            double firstStep = variant == "blank" ? 48d : 24d;
            TestAssert.True(Math.Abs(baselines[0] - baselines[1] - firstStep) < .002d &&
                Math.Abs(baselines[1] - baselines[2] - 24d) < .002d,
                "The authored line grid includes the intermediate blank line when present.");
        }
    }

    private static PdfPage Render(bool table, string anchor, bool autofit, string variant, bool literal, double height, bool clip = true,
        double width = 288, int? defaultTabSize = null, string bullet = "")
    {
        string text = variant switch
        {
            "crlf" when literal => Run("Alpha&#xD;&#xA;Beta&#xD;&#xA;Gamma"),
            "split" when literal => Run("Al") + Run("pha&#xA;Be") + Run("ta&#xA;Gamma"),
            "split" => Run("Al") + Run("pha") + Break() + Run("Be") + Run("ta") + Break() + Run("Gamma"),
            "blank" when literal => Run("&#xA;Alpha&#xA;&#xA;Beta&#xA;Gamma&#xA;"),
            "blank" => Break() + Run("Alpha") + Break() + Break() + Run("Beta") + Break() + Run("Gamma") + Break(),
            "mixed-size" when literal => Run("Alpha&#xA;", 12) + Run("Beta&#xA;", 18) + Run("Gamma"),
            "mixed-size" => Run("Alpha", 12) + Break(12) + Run("Beta", 18) + Break(18) + Run("Gamma"),
            "compact" => Run("AVAg", 20) + Break(20) + Run("AVAq", 20),
            "tab" => Run("AA&#x9;BBB", 20),
            "shifted" => Run("H", 20) + Run("g", 20, baseline: -30000),
            "unshifted" => Run("H", 20) + Run("g", 20),
            "list-marker" => Run("Hg", 20),
            "fixed-prose" or "natural-prose" => Run("Alpha Beta Gamma"),
            _ when literal => Run("Alpha&#xA;Beta&#xA;Gamma"),
            _ => Run("Alpha") + Break() + Run("Beta") + Break() + Run("Gamma")
        };
        string spacing = variant switch
        {
            "natural-prose" or "shifted" or "unshifted" => "",
            "compact" => """<a:lnSpc><a:spcPts val="1600"/></a:lnSpc>""",
            _ => """<a:lnSpc><a:spcPts val="2400"/></a:lnSpc>"""
        };
        string clipAttribute = clip ? """ vertOverflow="clip" """ : "";
        string tabAttribute = defaultTabSize is { } stop ? FormattableString.Invariant($""" defTabSz="{stop * 12700}" """) : "";
        string body = $$"""
            <a:bodyPr anchor="{{anchor}}"{{clipAttribute}} lIns="0" rIns="0" tIns="0" bIns="0">{{(autofit ? "<a:noAutofit/>" : "")}}</a:bodyPr><a:lstStyle/>
            <a:p><a:pPr{{tabAttribute}}>{{spacing}}{{bullet}}<a:defRPr sz="2400"><a:latin typeface="DejaVu Sans"/></a:defRPr></a:pPr>{{text}}</a:p>
            """;
        string emuHeight = ((int)(height * 12700)).ToString(System.Globalization.CultureInfo.InvariantCulture);
        string emuWidth = FormattableString.Invariant($"{(int)(width * 12700)}");
        string precedingRow = variant == "list-marker" ? """<a:tr h="609600"><a:tc><a:tcPr/></a:tc></a:tr>""" : "";
        string tableHeight = FormattableString.Invariant($"{(int)((height + (precedingRow.Length == 0 ? 0d : 48d)) * 12700)}");
        string content = table ? $$"""
            <p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Break composition table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
            <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="{{emuWidth}}" cy="{{tableHeight}}"/></p:xfrm>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>
            <a:tblGrid><a:gridCol w="{{emuWidth}}"/></a:tblGrid>{{precedingRow}}<a:tr h="{{emuHeight}}"><a:tc><a:txBody>{{body}}</a:txBody>
            <a:tcPr anchor="{{anchor}}" marL="0" marR="0" marT="0" marB="0"/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>
            """ : $$"""
            <p:sp><p:nvSpPr><p:cNvPr id="2" name="Break composition"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
            <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="{{emuWidth}}" cy="{{emuHeight}}"/></a:xfrm><a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
            <p:txBody>{{body}}</p:txBody></p:sp>
            """;
        var entries = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = $$"""
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                <p:cSld><p:spTree>{{content}}</p:spTree></p:cSld></p:sld>
                """
        };
        using var input = TestFixtures.CreateZipPackage(entries);
        using var package = OoxPackage.Open(input, default);
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage page = new PptxRenderer(new PortableRenderingTests.PinnedResolver())
            .RenderPagesAsync(new PptxReader().Read(package, default), package, diagnostics.Add, default)
            .ToBlockingEnumerable().Single();
        TestAssert.Equal(0, diagnostics.Count);
        return page;
    }

    private static string Run(string text, int size = 24, int? baseline = null)
    {
        string shift = baseline is { } value ? FormattableString.Invariant($""" baseline="{value}" """) : "";
        return $"""<a:r><a:rPr sz="{size * 100}"{shift}><a:latin typeface="DejaVu Sans"/></a:rPr><a:t>{text}</a:t></a:r>""";
    }

    private static string Break(int size = 24) =>
        $"<a:br><a:rPr sz=\"{size * 100}\"><a:latin typeface=\"DejaVu Sans\"/></a:rPr></a:br>";
}
