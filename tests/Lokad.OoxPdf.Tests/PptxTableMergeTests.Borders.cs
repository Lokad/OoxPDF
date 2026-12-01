using System.Text.RegularExpressions;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxTableMergeTests
{
    public static void PptxDefaultTableSidesEndAtMeasuredRows()
    {
        const string shortRow = """<a:tr h="457200"><a:tc/><a:tc/></a:tr>""";
        const string mergedRows = """
            <a:tr h="457200"><a:tc rowSpan="2"/><a:tc/></a:tr>
            <a:tr h="457200"><a:tc vMerge="1"/><a:tc/></a:tr>
            """;

        CheckSides(Render(shortRow, 1828800), 432, 431.5);
        PdfPage merged = Render(mergedRows, 914400);
        CheckSides(merged, 396, 395.5);
        TestAssert.True(BorderStrokes(merged).Contains("179.5 432 m 288 432 l S"),
            "The internal row line still skips the merged cell.");

        static void CheckSides(PdfPage page, int bottom, double sideEnd)
        {
            string[] strokes = BorderStrokes(page);
            TestAssert.True(strokes.Contains(FormattableString.Invariant($"71.5 {bottom} m 288.5 {bottom} l S")),
                "The horizontal border marks the final measured row.");
            foreach (int side in new[] { 72, 288 })
            {
                string start = FormattableString.Invariant($"{side} 468.5 m {side} ");
                TestAssert.Equal(start + FormattableString.Invariant($"{sideEnd} l S"),
                    strokes.Single(stroke => stroke.StartsWith(start, StringComparison.Ordinal)));
            }
        }

        static PdfPage Render(string rows, int frameHeight)
        {
            using var input = TestFixtures.CreateZipPackage(PptxTests.BasicSlidePackageEntries(FormattableString.Invariant($$"""
                <p:sld xmlns:p="{{P}}" xmlns:a="{{A}}"><p:cSld><p:spTree>
                  <p:graphicFrame><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="{{frameHeight}}"/></p:xfrm>
                    <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                      <a:tblPr><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>
                      <a:tblGrid><a:gridCol w="1371600"/><a:gridCol w="1371600"/></a:tblGrid>
                      {{rows}}
                    </a:tbl></a:graphicData></a:graphic>
                  </p:graphicFrame>
                </p:spTree></p:cSld></p:sld>
                """)));
            return PptxTests.RenderSingleSlidePage(input);
        }
    }

    public static void PptxDefaultGridSkipsInteriorDividersAcrossMergedRows()
    {
        foreach (bool rightToLeft in new[] { false, true })
        {
            PdfPage merged = Render(rightToLeft, collapseGrid: false);
            PdfPage collapsed = Render(rightToLeft, collapseGrid: true);
            string[] strokes = BorderStrokes(merged);
            TestAssert.True(strokes.SequenceEqual(BorderStrokes(collapsed)),
                "The internal grid slot must not add a visible divider through the rectangular merge.");
            TestAssert.True(strokes.Contains(rightToLeft ? "216 468.5 m 216 324 l S" : "360 468.5 m 360 324 l S"),
                "The vertical divider between the merged and neighboring cells remains visible.");
            TestAssert.True(strokes.Contains(rightToLeft ? "72 396 m 216.5 396 l S" : "359.5 396 m 504 396 l S"),
                "The horizontal divider remains visible past the merged cell.");
            TestAssert.Equal(collapsed.Content, merged.Content);
            string[] words = DocxCommentsTests.ReadEmbeddedGlyphTextShows(merged).Select(show => show.Text).ToArray();
            TestAssert.True(words.SequenceEqual(["Merged block", "Right tail", "Below right"]),
                "The merged cell and both neighbors retain their text.");
        }

        static PdfPage Render(bool rightToLeft, bool collapseGrid)
        {
            PdfPage? rendered = null;
            WithSlide("rectangle", slide =>
            {
                slide.Descendants(A + "tblPr").Single().SetAttributeValue("rtl", rightToLeft ? "1" : "0");
                if (!collapseGrid) return;
                var columns = slide.Descendants(A + "gridCol").ToArray();
                columns[0].SetAttributeValue("w", (long)columns[0].Attribute("w")! + (long)columns[1].Attribute("w")!);
                columns[1].Remove();
                foreach (var row in slide.Descendants(A + "tr"))
                {
                    var cells = row.Elements(A + "tc").ToArray();
                    cells[0].SetAttributeValue("gridSpan", null);
                    cells[1].Remove();
                }
            }, path =>
            {
                using FileStream input = File.OpenRead(path);
                rendered = PptxTests.RenderSingleSlidePage(input, new TestFaceFontResolver());
            });
            return rendered ?? throw new InvalidOperationException("The merged grid control produced no page.");
        }
    }

    public static void PptxTableBordersKeepDisconnectedSourceIntervals()
    {
        foreach (bool vertical in new[] { false, true })
        {
            PdfPage page = RenderBorderIntervals(vertical, null);
            string[] expected = vertical
                ? ["180 252 m 180 324.375 l S", "180 395.625 m 180 468 l S"]
                : ["72 468 m 180.375 468 l S", "287.625 468 m 396 468 l S"];
            TestAssert.True(BorderStrokes(page).SequenceEqual(expected),
                "An explicitly borderless middle cell separates the two source edges at the default 0.75pt width: " + string.Join("; ", BorderStrokes(page)));
            CheckBorderContent(page);
        }
    }

    public static void PptxTableBordersMergeConnectedEdgesAndKeepStyleOwners()
    {
        foreach (bool vertical in new[] { false, true })
        {
            PdfPage connected = RenderBorderIntervals(vertical, "FF0000");
            TestAssert.Equal(vertical ? "180 252 m 180 468 l S" : "72 468 m 396 468 l S", BorderStrokes(connected).Single());
            CheckBorderContent(connected);
            PdfPage distinct = RenderBorderIntervals(vertical, "0000FF");
            TestAssert.Equal(3, BorderStrokes(distinct).Length);
            TestAssert.Contains("0 0 1 RG", distinct.Content);
            TestAssert.True(!BorderStrokes(distinct).Contains(vertical ? "180 252 m 180 468 l S" : "72 468 m 396 468 l S"),
                "A differently styled middle edge does not reconnect the separated red intervals.");
            CheckBorderContent(distinct);
        }
    }

    public static void PptxTableBordersKeepPaintedDashStylesAndState()
    {
        foreach (bool vertical in new[] { false, true })
        {
            PdfPage separated = RenderBorderIntervals(vertical, null, ["dash", "solid", "dash"]);
            TestAssert.Equal(2, BorderStrokes(separated).Length);
            TestAssert.Contains("[3 2.25 ] 0 d", separated.Content);
            TestAssert.Contains("[] 0 d", separated.Content);
            CheckBorderContent(separated);

            PdfPage aliases = RenderBorderIntervals(vertical, "FF0000", ["dash", "sysDash", "dash"]);
            TestAssert.Equal(vertical ? "180 252 m 180 468 l S" : "72 468 m 396 468 l S", BorderStrokes(aliases).Single());
            TestAssert.Equal(1, aliases.Content.Split("[3 2.25 ] 0 d", StringSplitOptions.None).Length - 1);
            CheckBorderContent(aliases);

            PdfPage mixed = RenderBorderIntervals(vertical, "FF0000", ["dash", "dot", "solid"], round: true);
            TestAssert.Equal(3, BorderStrokes(mixed).Length);
            TestAssert.Contains("[3 2.25 ] 0 d", mixed.Content);
            TestAssert.Contains("[0.75 1.5 ] 0 d", mixed.Content);
            TestAssert.Equal(3, mixed.Content.Split("1 J", StringSplitOptions.None).Length - 1);
            TestAssert.Equal(3, mixed.Content.Split("0 J", StringSplitOptions.None).Length - 1);
            TestAssert.Equal(3, mixed.Content.Split("1 j", StringSplitOptions.None).Length - 1);
            TestAssert.Equal(3, mixed.Content.Split("0 j", StringSplitOptions.None).Length - 1);
            CheckBorderContent(mixed);
        }
    }

    private static string[] BorderStrokes(PdfPage page) => Regex.Matches(page.Content, @"(?m)^[^\r\n]+ m [^\r\n]+ l S\r?$")
        .Select(match => match.Value.TrimEnd('\r')).ToArray();

    private static void CheckBorderContent(PdfPage page)
    {
        string text = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page).Select(show => show.Text));
        foreach (string label in new[] { "ONE", "GAP", "THREE" })
        {
            TestAssert.Contains(label, text);
            TestAssert.Equal(label.Length, PortableRenderingTests.ReadPaintedSourceLabel(page, label).Count);
        }
        TestAssert.True(page.ExtGStates.Any(state => state.StrokeAlpha == .5d), "Union keeps the authored border opacity.");
        PdfContentValidator.ValidatePage(page, 0, default);
    }

    private static PdfPage RenderBorderIntervals(bool vertical, string? middleColor, string[]? dashPresets = null, bool round = false)
    {
        string Cell(int index)
        {
            string? color = index == 1 ? middleColor : "FF0000";
            string border = string.Concat(new[] { "L", "R", "T", "B" }.Select(side =>
                "<a:ln" + side + (round ? " cap=\"rnd\"" : "") + ">" + (color is not null && side == (vertical ? "R" : "T")
                    ? "<a:solidFill><a:srgbClr val=\"" + color + "\"><a:alpha val=\"50000\"/></a:srgbClr></a:solidFill>" +
                        (dashPresets is null ? "" : "<a:prstDash val=\"" + dashPresets[index] + "\"/>") + (round ? "<a:round/>" : "")
                    : "<a:noFill/>") + "</a:ln" + side + ">"));
            string text = new[] { "ONE", "GAP", "THREE" }[index];
            return "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz=\"1800\"><a:latin typeface=\"DejaVu Sans\"/></a:rPr><a:t>" +
                text + "</a:t></a:r></a:p></a:txBody><a:tcPr>" + border + "</a:tcPr></a:tc>";
        }
        string grid = string.Concat(Enumerable.Repeat("<a:gridCol w=\"1371600\"/>", vertical ? 1 : 3));
        string rows = vertical ? string.Concat(Enumerable.Range(0, 3).Select(index => "<a:tr h=\"914400\">" + Cell(index) + "</a:tr>"))
            : "<a:tr h=\"914400\">" + string.Concat(Enumerable.Range(0, 3).Select(Cell)) + "</a:tr>";
        string frame = $"<p:graphicFrame><p:xfrm><a:off x=\"914400\" y=\"914400\"/><a:ext cx=\"{(vertical ? 1371600 : 4114800)}\" cy=\"{(vertical ? 2743200 : 914400)}\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\"><a:tbl><a:tblGrid>{grid}</a:tblGrid>{rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>";
        using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(), ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(), ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/slides/slide1.xml"] = $"<p:sld xmlns:p=\"{P}\" xmlns:a=\"{A}\"><p:cSld><p:spTree>{frame}</p:spTree></p:cSld></p:sld>"
        });
        using var package = OoxPackage.Open(input, default);
        return new PptxRenderer(new PortableRenderingTests.PinnedResolver()).RenderPagesAsync(new PptxReader().Read(package, default), package, null, default).ToBlockingEnumerable().Single();
    }
}
