using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxParagraphShadingTests
{
    private static string Cases => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
        "..", "..", "..", "Cases", "ParagraphShading"));

    public static void DocxEnabledSolidPageBackgroundPaintsEverySheetBeforeContent()
    {
        const string themed = "w:color=\"FFFFFF\" w:themeColor=\"accent1\" w:themeTint=\"80\"";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var baseline = Render(mode, null, null);
            foreach (var (attributes, expected) in new[]
                { (themed, "7FE5F4"), (themed + " w:themeShade=\"40\"", "7FE5F4"),
                    ("w:color=\"A4C8DC\"", "A4C8DC"),
                    ("w:color=\"A4C8DC\" w:themeColor=\"accent6\" w:themeTint=\"80\"", "A4C8DC"),
                    ("w:themeColor=\"accent1\" w:themeTint=\"FF\"", "12BFD8") })
            {
                var pages = Render(mode, "<w:displayBackgroundShape/>", attributes);
                TestAssert.Equal(2, pages.Length);
                for (int i = 0; i < pages.Length; i++)
                {
                    var page = pages[i];
                    var fill = ReadRectangles(page.Content).Single();
                    TestAssert.Equal((expected, 0d, 0d, page.Width, page.Height),
                        (fill.Color, fill.X, fill.Y, fill.Width, fill.Height));
                    TestAssert.True(page.Content.EndsWith(baseline[i].Content, StringComparison.Ordinal),
                        "The full-page fill comes before the unchanged content of each physical page.");
                }
            }
            foreach (var (setting, attrs, child) in new[]
                { ((string?)null, themed, ""), ("<w:displayBackgroundShape w:val=\"0\"/>", themed, ""),
                    ("<w:displayBackgroundShape/>", themed, "<v:background xmlns:v=\"urn:schemas-microsoft-com:vml\"/>") })
                TestAssert.True(Render(mode, setting, attrs, child).Select(page => page.Content)
                    .SequenceEqual(baseline.Select(page => page.Content)),
                    "Absent, disabled and complex backgrounds preserve the original page streams.");
        }

        static PdfPage[] Render(OoxPdfDocxMarkupMode mode, string? setting, string? attrs, string child = "")
        {
            var document = DocxInlineCompositionTests.ReadMutation("docx-tables", mode, false, false, (xml, w, _) =>
            {
                XElement root = xml.Root!;
                XElement body = root.Element(w + "body")!;
                body.ReplaceNodes(
                    new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", "First body label"))),
                    new XElement(w + "p", new XElement(w + "pPr", new XElement(w + "pageBreakBefore")),
                        new XElement(w + "r", new XElement(w + "t", "Second body label"))),
                    new XElement(w + "sectPr", new XElement(w + "pgSz", new XAttribute(w + "w", 12240), new XAttribute(w + "h", 15840))));
                root.Element(w + "background")?.Remove();
                if (attrs is not null)
                    body.AddBeforeSelf(XElement.Parse($"<w:background xmlns:w=\"{w}\" {attrs}>{child}</w:background>"));
            }, packageChange: zip =>
            {
                Replace("word/settings.xml", $"""
                    <w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{setting}</w:settings>
                    """);
                Replace("word/theme/theme1.xml", """
                    <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <a:themeElements><a:clrScheme><a:accent1><a:srgbClr val="12BFD8"/></a:accent1></a:clrScheme></a:themeElements>
                    </a:theme>
                    """);

                void Replace(string name, string text)
                {
                    zip.GetEntry(name)!.Delete();
                    using var writer = new StreamWriter(zip.CreateEntry(name).Open());
                    writer.Write(text);
                }
            });
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
        }
    }

    public static void DocxStandaloneLeftBorderFollowsPlacedExactLinesIncludingBlank()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var baseline = Render(null);
            var integer = Render("4");
            var fractional = Render("4.25");
            var fullSlots = ReadRectangles(integer.Content).Where(rect => rect.Color == "552233").ToArray();
            var fractionalSlots = ReadRectangles(fractional.Content).Where(rect => rect.Color == "552233").ToArray();
            TestAssert.Equal(3, fullSlots.Length);
            TestAssert.Equal(3, fractionalSlots.Length);
            var originalText = PortableRenderingTests.ReadPaintedSourceLabels(baseline, ["OPEN", "LAST", "FOLLOWER"]);
            for (int i = 0; i < fullSlots.Length; i++)
            {
                var band = fullSlots[i];
                TestAssert.Equal(1.44d, band.Width);
                TestAssert.Equal(12d, band.Height);
                TestAssert.True(Math.Abs(band.Y + band.Height - (originalText[0][0].Origin.Y + 9.6d - i * 12d)) < .002d,
                    "Each strip follows its placed line box, including the blank middle line.");
                TestAssert.True(Math.Abs(band.X - fractionalSlots[i].X - .25d) < .001d,
                    "The authored gap moves only the painted side edge.");
            }
            foreach (var page in new[] { integer, fractional })
            {
                var text = PortableRenderingTests.ReadPaintedSourceLabels(page, ["OPEN", "LAST", "FOLLOWER"]);
                for (int i = 0; i < text.Count; i++)
                    TestAssert.Equal(originalText[i][0].Origin, text[i][0].Origin);
            }
            TestAssert.True(!ReadRectangles(Render("-1").Content).Any(rect => rect.Color == "552233"),
                "A negative gap retains the existing fallback.");

            PdfPage Render(string? gap)
            {
                var document = DocxInlineCompositionTests.ReadMutation("docx-tables", mode, false, false, (xml, w, _) =>
                {
                    var body = xml.Root!.Element(w + "body")!;
                    body.Elements().Where(e => e.Name != w + "sectPr").Remove();
                    body.AddFirst(new XElement(w + "p",
                            new XElement(w + "pPr",
                                gap is null ? null : new XElement(w + "pBdr", new XElement(w + "left",
                                    new XAttribute(w + "val", "single"), new XAttribute(w + "sz", 12),
                                    new XAttribute(w + "space", gap), new XAttribute(w + "color", "552233"))),
                                new XElement(w + "spacing", new XAttribute(w + "line", 240),
                                    new XAttribute(w + "lineRule", "exact"))),
                            new XElement(w + "r", new XElement(w + "t", "OPEN"), new XElement(w + "br"),
                                new XElement(w + "br"), new XElement(w + "t", "LAST"))),
                        new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", "FOLLOWER"))));
                });
                return new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                        mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                            OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
                    .RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            }
        }
    }

    public static void DocxEquivalentExactParagraphBordersShareAFittingGroup()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var ordinary = RenderExactParagraphBorderGroup(mode, "omitted").Single();
            foreach (var (kind, size, stripes, gap) in new[]
            {
                ("double", 12, new[] { 1.5d, 1.5d }, 1.5d),
                ("triple", 12, new[] { 1.5d, 1.5d, 1.5d }, 1.5d),
                ("thinThickSmallGap", 4, new[] { .5d, .75d }, .75d),
                ("thinThickThinSmallGap", 4, new[] { .75d, .5d, .75d }, .75d),
                ("thinThickMediumGap", 12, new[] { 1.5d, .75d }, .75d),
                ("thickThinMediumGap", 12, new[] { .75d, 1.5d }, .75d),
                ("thickThinLargeGap", 4, new[] { .75d, 1.5d }, .5d),
                ("thinThickThinLargeGap", 4, new[] { .75d, 1.5d, .75d }, .5d)
            })
            {
                var page = RenderExactParagraphBorderGroup(mode, "group", kind: kind, authoredSize: size).Single();
                AssertGroup(ordinary, page, stripes, gap);
            }

            foreach (var (variant, height, auto, kind) in new[] { ("group", 84, false, "triple"),
                ("different", 792, false, "double"), ("group", 792, true, "thinThickThinLargeGap"),
                ("overlong", 792, false, "double"), ("group", 792, false, "thinThickLargeGap") })
                TestAssert.True(RenderExactParagraphBorderGroup(mode, variant, height, auto, kind).Select(p => p.Content)
                    .SequenceEqual(RenderExactParagraphBorderGroup(mode, variant == "overlong" ? "omitted-long" : "omitted", height, auto).Select(p => p.Content)),
                    "A pressured, nonmatching, automatic, multiline or unsupported group retains its unbordered source layout.");
        }

        static void AssertGroup(PdfPage ordinary, PdfPage page, double[] stripes, double gap)
        {
            const double edgeSpace = 4d;
            const double line = 12d;
            const double visibleScale = .96d;
            double nominalBand = stripes.Sum() + (stripes.Length - 1) * gap;
            var baselines = Baselines(page);
            var baseline = Baselines(ordinary);
            double separation = line + 2d * edgeSpace + nominalBand;
            TestAssert.Equal(baseline["Before"], baselines["Before"]);
            TestAssert.True(Math.Abs(baseline["Group one"] - baselines["Group one"] - edgeSpace - nominalBand) < .001d &&
                Math.Abs(baselines["Group one"] - baselines["Group two"] - separation) < .001d &&
                Math.Abs(baselines["Group two"] - baselines["Group three"] - separation) < .001d &&
                Math.Abs(baseline["After"] - baselines["After"] - 6d * edgeSpace - 4d * nominalBand) < .001d,
                "The exterior and intervening border slots reserve their height while the ordinary exact line pitch stays intact.");

            var spans = Regex.Matches(page.Content, @"(?m)^([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) re f\r?$")
                .Select(match => (X: Read(match, 1), Y: Read(match, 2), Width: Read(match, 3), Height: Read(match, 4)))
                .OrderByDescending(band => band.Y).ToArray();
            TestAssert.Equal(4 * stripes.Length, spans.Length);
            var labels = new[] { "Before", "Group one", "Group two", "Group three", "After" };
            for (int i = 0; i < spans.Length; i++)
            {
                var band = spans[i];
                int stripe = i % stripes.Length;
                int slot = i / stripes.Length;
                TestAssert.True(Math.Abs(band.Height - stripes[stripe] * visibleScale) < .001d &&
                    band.X == spans[0].X && band.Width == spans[0].Width && band.Width > 400d,
                    "Every strip paints the selected style's measured width across the group.");
                if (stripe != 0)
                    TestAssert.True(Math.Abs(spans[i - 1].Y - band.Y - band.Height - gap * visibleScale) < .001d,
                        "Adjacent strips leave the selected style's clear gap.");
                TestAssert.True(band.Y > baselines[labels[slot + 1]] && band.Y + band.Height < baselines[labels[slot]],
                    "Exterior and between strips stay in their individual text-free slots.");
            }
        }

        static double Read(Match match, int index) => double.Parse(match.Groups[index].Value, CultureInfo.InvariantCulture);

        static Dictionary<string, double> Baselines(PdfPage page) =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, honorActualText: false)
                .Where(show => show.Text.Length != 0).GroupBy(show => show.Y).ToDictionary(
                    group => string.Concat(group.Select(show => show.Text)).TrimEnd(), group => group.Key);
    }

    public static void DocxUniformDoubleParagraphBoxGroupJoinsOuterAndBreaksInnerRails()
    {
        const double stripe = 1.44d;
        string[] labels = ["Before", "Group one", "Group two", "Group three", "After"];
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var page = RenderExactParagraphBorderGroup(mode, "group", boxed: true).Single();
            var stored = RenderExactParagraphBorderGroup(mode, "group", boxed: true, stored: true).Single();
            TestAssert.Equal(page.Content, stored.Content);
            var rings = ReadBoxBorderContours(page, 2);
            TestAssert.Equal(4, rings.Length);
            var (innerOuter, outer) = (rings[3][0], rings[3][1]);
            for (int line = 0; line < 3; line++)
            {
                var (opening, inner) = (rings[line][0], rings[line][1]);
                TestAssert.True(Math.Abs(opening.Left - inner.Left - stripe) < .001d &&
                    Math.Abs(inner.Right - opening.Right - stripe) < .001d &&
                    Math.Abs(opening.Bottom - inner.Bottom - stripe) < .001d &&
                    Math.Abs(inner.Top - opening.Top - stripe) < .001d,
                    "Each paragraph owns one closed inner ring.");
                TestAssert.True(Math.Abs(inner.Left - innerOuter.Left - stripe) < .001d &&
                    Math.Abs(innerOuter.Right - inner.Right - stripe) < .001d,
                    "The interior gap between the side rails remains open.");
                if (line > 0)
                    TestAssert.True(Math.Abs(rings[line - 1][1].Bottom - inner.Top - stripe) < .001d,
                        "The between stripes join the inner rails and break those rails across the clear gap.");
            }
            TestAssert.True(Math.Abs(outer.Top - rings[0][0].Top - 3d * stripe) < .001d &&
                Math.Abs(rings[2][0].Bottom - outer.Bottom - 3d * stripe) < .001d &&
                Math.Abs(innerOuter.Left - outer.Left - stripe) < .001d &&
                Math.Abs(outer.Right - innerOuter.Right - stripe) < .001d,
                "The outer ring must enclose the complete group, including each between slot.");

            var actual = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true).ToArray();
            var horizontal = DocxCommentsTests.ReadEmbeddedGlyphTextShows(
                RenderExactParagraphBorderGroup(mode, "group").Single(), usePageCoordinates: true).ToArray();
            foreach (string label in labels)
            {
                var current = actual.Single(show => show.Text.Trim() == label);
                var former = horizontal.Single(show => show.Text.Trim() == label);
                TestAssert.Equal((former.X, former.Y), (current.X, current.Y));
            }
            DocxInlineCompositionTests.AssertSourceLabelsPaint(page, mode, labels, "uniform double paragraph group");
            AssertOmitted(RenderExactParagraphBorderGroup(mode, "different", boxed: true),
                RenderExactParagraphBorderGroup(mode, "omitted"));
            AssertOmitted(RenderExactParagraphBorderGroup(mode, "group", 84, boxed: true),
                RenderExactParagraphBorderGroup(mode, "omitted", 84));
        }

        static void AssertOmitted(PdfPage[] fallback, PdfPage[] omitted) =>
            TestAssert.True(fallback.Select(page => page.Content).SequenceEqual(omitted.Select(page => page.Content)),
                "Nonmatching or nonfitting boxed groups leave the original page streams unchanged.");
    }

    private static PdfPage[] RenderExactParagraphBorderGroup(OoxPdfDocxMarkupMode mode, string variant, int height = 792, bool auto = false,
        string kind = "double", int authoredSize = 12, bool boxed = false, bool stored = false)
    {
        var document = DocxInlineCompositionTests.ReadMutation("ParagraphShading/flow", mode, false, false, (xml, w, _) =>
        {
            XElement body = xml.Root!.Element(w + "body")!;
            XElement section = body.Element(w + "sectPr")!;
            foreach (var child in body.Elements().Where(child => child != section).ToArray()) child.Remove();
            section.Element(w + "pgSz")!.SetAttributeValue(w + "h", height * 20);
            var margins = section.Element(w + "pgMar")!;
            margins.SetAttributeValue(w + "top", 360);
            margins.SetAttributeValue(w + "bottom", 360);
            string[] sides = boxed ? ["top", "left", "bottom", "right", "between"] : ["top", "bottom", "between"];
            for (int i = 0; i < 5; i++)
            {
                bool member = i is >= 1 and <= 3;
                int size = variant == "different" && i == 2 ? 24 : authoredSize;
                string label = new[] { "Before", "Group one", "Group two", "Group three", "After" }[i];
                if (i == 2 && variant is "overlong" or "omitted-long") label = string.Concat(Enumerable.Repeat(label + " ", 35));
                XElement? borders = member && !variant.StartsWith("omitted", StringComparison.Ordinal) ?
                    new XElement(w + "pBdr", sides.Select(edge => new XElement(w + edge,
                        new XAttribute(w + "val", kind), new XAttribute(w + "sz", size),
                        new XAttribute(w + "space", 4), new XAttribute(w + "color", "1E2761")))) : null;
                section.AddBeforeSelf(new XElement(w + "p", new XElement(w + "pPr", borders,
                    new XElement(w + "spacing", new XAttribute(w + "before", 0), new XAttribute(w + "after", 0),
                        new XAttribute(w + "line", 240), new XAttribute(w + "lineRule", auto ? "auto" : "exact"))),
                    new XElement(w + "r", new XElement(w + "rPr", new XElement(w + "sz", new XAttribute(w + "val", 18))),
                        new XElement(w + "t", label))));
            }
            if (stored)
            {
                var members = body.Elements(w + "p").Skip(1).Take(3).ToArray();
                var storedContent = new XElement(w + "sdtContent");
                members[0].AddBeforeSelf(new XElement(w + "sdt", new XElement(w + "sdtPr"), storedContent));
                foreach (var member in members)
                {
                    member.Remove();
                    storedContent.Add(member);
                }
            }
        });
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
            mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
        return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
    }

    public static void DocxIsolatedDoubleParagraphBoxesPaintTwoRingsAndReserveBothEdges()
    {
        int[] sizes = [4, 6, 12, 24];
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            PdfPage page = Render(sizes, "double").Single();
            PdfPage ordinary = Render(sizes, "omitted").Single();
            var baselines = Baselines(page);
            var unbordered = Baselines(ordinary);
            TestAssert.Equal(unbordered["Marker 0"], baselines["Marker 0"]);
            var outlines = ReadBoxBorderContours(page, 4);
            TestAssert.Equal(sizes.Length, outlines.Length);
            TestAssert.Equal(0, ReadBoxBorderContours(ordinary, 4).Length);
            for (int i = 0; i < sizes.Length; i++)
            {
                double stripe = sizes[i] / 8d * .96d;
                double pitch = 12d + 4d + 3d * sizes[i] / 8d;
                double label = baselines[$"Box {i + 1}"];
                TestAssert.True(Math.Abs(baselines[$"Marker {i}"] - label - pitch) < .001d &&
                    Math.Abs(label - baselines[$"Marker {i + 1}"] - pitch) < .001d,
                    "Each source line and its following marker reserve the authored border and space.");
                var inner = outlines[i][0];
                TestAssert.Equal(outlines[0][0].Left, inner.Left);
                TestAssert.Equal(outlines[0][0].Right, inner.Right);
                TestAssert.True(inner.Bottom < label && label < inner.Top &&
                    Math.Abs(inner.Top - inner.Bottom - 20d) < .001d,
                    "The untorn exact 12pt slot and its two 4pt distances own the inner box.");
                for (int contour = 1; contour <= 3; contour++)
                {
                    var next = outlines[i][contour];
                    double delta = stripe * contour;
                    TestAssert.True(Math.Abs(inner.Left - next.Left - delta) < .001d &&
                        Math.Abs(next.Right - inner.Right - delta) < .001d &&
                        Math.Abs(inner.Bottom - next.Bottom - delta) < .001d &&
                        Math.Abs(next.Top - inner.Top - delta) < .001d,
                        "Two ink rings leave the same-width clear gap along every edge and corner.");
                }
            }

            var link = page.Annotations.Single();
            var originalLink = ordinary.Annotations.Single();
            TestAssert.True(link.Destination is { PageIndex: 0 } && originalLink.Destination is { PageIndex: 0 } &&
                link.X == originalLink.X && link.Width == originalLink.Width,
                "The boxed paragraph keeps the complete link and the following bookmark.");
            DocxInlineCompositionTests.AssertSourceLabelsPaint(page, mode,
                ["Marker 0", "Box 1", "Marker 1", "Box 2", "Marker 2", "Box 3", "Marker 3", "Box 4", "Marker 4"],
                "isolated double paragraph boxes");

            PdfPage singleSides = Render([12], "single-sides").Single();
            var mixedBaselines = Baselines(singleSides);
            TestAssert.True(Math.Abs(mixedBaselines["Marker 0"] - mixedBaselines["Box 1"] - 20.5d) < .001d &&
                Math.Abs(mixedBaselines["Box 1"] - mixedBaselines["Marker 1"] - 20.5d) < .001d,
                "The horizontal double edges reserve the same space with single side rails.");
            var mixedPaint = ReadBorderRectangles(singleSides);
            TestAssert.Equal(6, mixedPaint.Length);
            var bands = mixedPaint.Where(rectangle => rectangle.Width > 1.44d).ToArray();
            var rails = mixedPaint.Where(rectangle => rectangle.Width <= 1.44d).OrderBy(rectangle => rectangle.X).ToArray();
            TestAssert.Equal(4, bands.Length);
            TestAssert.Equal(2, rails.Length);
            TestAssert.True(bands.All(band => band.X == rails[0].X && Math.Abs(band.Height - 1.44d) < .001d &&
                Math.Abs(band.X + band.Width - rails[1].X - rails[1].Width) < .001d) &&
                Math.Abs(bands[1].Y - bands[0].Y - 2.88d) < .001d &&
                Math.Abs(bands[3].Y - bands[2].Y - 2.88d) < .001d &&
                rails.All(rail => Math.Abs(rail.Width - 1.44d) < .001d &&
                    Math.Abs(rail.Y - bands[1].Y - bands[1].Height) < .001d &&
                    Math.Abs(rail.Y + rail.Height - bands[2].Y) < .001d),
                "The rails join the inner horizontal stripes and leave both double gaps open across the full width.");
            TestAssert.True(singleSides.Annotations.Single().Destination is { PageIndex: 0 },
                "The single side rails preserve the link destination.");
            DocxInlineCompositionTests.AssertSourceLabelsPaint(singleSides, mode,
                ["Marker 0", "Box 1", "Marker 1"], "double horizontal edges with single side rails");

            AssertFallback(Render([24], "mixed"), Render([24], "omitted"));
            AssertFallback(Render([24], "double", height: 56), Render([24], "omitted", height: 56));
            AssertFallback(Render([24], "single-sides", height: 56), Render([24], "omitted", height: 56));

            PdfPage[] Render(int[] widths, string kind, int height = 792)
            {
                var document = DocxInlineCompositionTests.ReadMutation("ParagraphShading/flow", mode, false, false, (xml, w, _) =>
                {
                    XElement body = xml.Root!.Element(w + "body")!;
                    XElement section = body.Element(w + "sectPr")!;
                    body.ReplaceNodes(section);
                    section.Element(w + "pgSz")!.SetAttributeValue(w + "h", height * 20);
                    XElement margins = section.Element(w + "pgMar")!;
                    margins.SetAttributeValue(w + "top", 360);
                    margins.SetAttributeValue(w + "bottom", 360);
                    for (int i = 0; i <= widths.Length; i++)
                    {
                        XElement? bookmark = i == widths.Length ? new XElement(w + "bookmarkStart",
                            new XAttribute(w + "id", 1), new XAttribute(w + "name", "BoxTarget")) : null;
                        section.AddBeforeSelf(Paragraph(null, $"Marker {i}", bookmark,
                            bookmark is null ? null : new XElement(w + "bookmarkEnd", new XAttribute(w + "id", 1))));
                        if (i == widths.Length) break;
                        XElement? borders = kind == "omitted" ? null : new XElement(w + "pBdr",
                            new[] { "top", "left", "bottom", "right" }.Select(edge => new XElement(w + edge,
                                new XAttribute(w + "val", IsSingleSide(edge) ? "single" : "double"),
                                new XAttribute(w + "sz", widths[i]), new XAttribute(w + "space", 4),
                                new XAttribute(w + "color", "1E2761"))));
                        section.AddBeforeSelf(Paragraph(borders, $"Box {i + 1}", linked: i == 0));
                    }

                    bool IsSingleSide(string edge) => kind switch
                    {
                        "mixed" => edge == "right",
                        "single-sides" => edge is "left" or "right",
                        _ => false,
                    };

                    XElement Paragraph(XElement? borders, string text, XElement? start = null,
                        XElement? end = null, bool linked = false)
                    {
                        var run = new XElement(w + "r", new XElement(w + "rPr",
                            new XElement(w + "sz", new XAttribute(w + "val", 18))), new XElement(w + "t", text));
                        return new(w + "p", new XElement(w + "pPr", borders,
                            new XElement(w + "spacing", new XAttribute(w + "before", 0), new XAttribute(w + "after", 0),
                                new XAttribute(w + "line", 240), new XAttribute(w + "lineRule", "exact"))),
                            start, linked ? new XElement(w + "hyperlink", new XAttribute(w + "anchor", "BoxTarget"), run) : run, end);
                    }
                });
                return new DocxRenderer(resolver, mode, geometry).RenderPagesAsync(document, null, default)
                    .ToBlockingEnumerable().ToArray();
            }
        }

        static void AssertFallback(PdfPage[] actual, PdfPage[] omitted)
        {
            TestAssert.True(actual.Select(page => page.Content).SequenceEqual(omitted.Select(page => page.Content)),
                "A nonmatching or nonfitting box leaves ordinary prose and pagination untouched.");
            TestAssert.True(actual.SelectMany(page => page.Annotations).SequenceEqual(omitted.SelectMany(page => page.Annotations)),
                "Ordinary fallback keeps the same link geometry and destination.");
        }

        static Dictionary<string, double> Baselines(PdfPage page) =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                .Where(show => show.Text.Length != 0).GroupBy(show => show.Y).ToDictionary(
                    group => string.Concat(group.Select(show => show.Text)).Trim(), group => group.Key);
    }

    private static (double Left, double Bottom, double Right, double Top)[][] ReadBoxBorderContours(PdfPage page, int count)
    {
        const string number = @"[-0-9.]+";
        const string point = @"[-0-9.]+ [-0-9.]+";
        string contour = $@"(?<left>{number}) (?<bottom>{number}) m\r?\n{point} l\r?\n" +
            $@"(?<right>{number}) (?<top>{number}) l\r?\n{point} l\r?\nh\r?\n";
        return Regex.Matches(page.Content, $@"(?m)^(?:{contour}){{{count}}}f\*")
            .Select(match => Enumerable.Range(0, count).Select(i =>
                (Read(match, "left", i), Read(match, "bottom", i), Read(match, "right", i), Read(match, "top", i))).ToArray())
            .ToArray();

        static double Read(Match match, string group, int index) =>
            double.Parse(match.Groups[group].Captures[index].Value, CultureInfo.InvariantCulture);
    }

    public static void DocxIsolatedParagraphBottomBorderPaintsAndReservesSpace()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            PdfPage baseline = Render(mode).Single();
            foreach (var (kind, size, space, stripe, stripeCount, reserve) in new[]
                { ("single", 6, 6, .72d, 1, 6.75d), ("thick", 12, 6, 1.44d, 1, 7.5d), ("double", 8, 8, .96d, 2, 11d) })
            {
                CheckBorder(baseline, Render(mode, kind, size, space).Single(), "1E2761", space, stripe, stripeCount, reserve);
            }

            foreach (string lineRule in new[] { "exact", "atLeast" })
            {
                var withoutBorder = Render(mode, lineRule: lineRule).Single();
                var withBorder = Render(mode, "single", 17, 12, lineRule: lineRule, color: "CE1730").Single();
                CheckBorder(withoutBorder, withBorder, "CE1730", space: 12, stripe: 2.04d, stripeCount: 1, reserve: 14.125d);
            }

            var cramped = Render(mode, lineRule: "exact", lineSpacing: 80, ownerText: "Owner pqyg line", ownerHalfPoints: 48).Single();
            var crampedBorder = Render(mode, "single", 17, 0, lineRule: "exact", lineSpacing: 80, color: "CE1730",
                ownerText: "Owner pqyg line", ownerHalfPoints: 48).Single();
            TestAssert.Equal(cramped.Content, crampedBorder.Content);

            foreach (var (kind, adjacent, between) in new[]
                { ("nil", false, false), ("single", true, false), ("single", false, true), ("double", true, false),
                    ("double", false, true), ("wave", false, false) })
                TestAssert.Equal(baseline.Content, Render(mode, kind, adjacent: adjacent, between: between).Single().Content);

            foreach (var (kind, space, size, height, stripeCount) in new[]
                { ("single", 6, 6, 85, 1), ("double", 8, 8, 88, 2) })
            {
                var fitting = height == 85 ? Render(mode, shortPageHeight: height) : Render(mode, "single", shortPageHeight: height);
                var bordered = Render(mode, kind, size, space, shortPageHeight: height);
                TestAssert.True(Lines(fitting[0]).ContainsKey("Owner · line") &&
                    !Lines(bordered[0]).ContainsKey("Owner · line") && Lines(bordered[1]).ContainsKey("Owner · line"),
                    "When the complete band does not fit, the border and its owner advance together.");
                var bands = ReadBorderRectangles(bordered[1]);
                TestAssert.Equal(0, ReadBorderRectangles(bordered[0]).Length);
                TestAssert.Equal(stripeCount, bands.Length);
                TestAssert.True(bands.All(band => band.Y >= 18d), "Every admitted stripe paints inside the next body frame.");
            }
        }

        static void CheckBorder(PdfPage baseline, PdfPage page, string color, int space, double stripe, int stripeCount, double reserve)
        {
            var bands = ReadBorderRectangles(page, color);
            TestAssert.Equal(stripeCount, bands.Length);
            TestAssert.True(bands.All(band => Math.Abs(band.Height - stripe) < .001d && band.Width > 400d &&
                band.X == bands[0].X && band.Width == bands[0].Width),
                "A centered line still owns the full paragraph-width rule at the authored thickness.");
            if (stripeCount == 2)
                TestAssert.True(Math.Abs(bands[1].Y - bands[0].Y - 2d * stripe) < .001d,
                    "The double border has an unpainted gap equal to either stripe.");

            var source = Lines(baseline);
            var painted = Lines(page);
            TestAssert.Equal(source["Owner · line"], painted["Owner · line"]);
            double moved = source["Following line"].Y - painted["Following line"].Y;
            TestAssert.True(Math.Abs(moved - reserve) < .001d,
                "The border and its gap add to the slot independently of collapsed paragraph spacing.");
            TestAssert.True(bands[^1].Y + bands[^1].Height <= painted["Owner · line"].Y - space &&
                bands[0].Y > painted["Following line"].Y, "The complete rule fits between owner and successor paint.");
        }

        static Dictionary<string, (double X, double Y)> Lines(PdfPage page) =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, honorActualText: false)
                .Where(show => show.Text.Length != 0).GroupBy(show => show.Y)
                .ToDictionary(group => string.Concat(group.Select(show => show.Text)).TrimEnd(),
                    group => (group.First().X, group.Key));

        static PdfPage[] Render(OoxPdfDocxMarkupMode mode, string? kind = null, int size = 6, int space = 6,
            bool adjacent = false, bool between = false, int? shortPageHeight = null, string? lineRule = null,
            int lineSpacing = 360, string color = "1E2761", string ownerText = "Owner · line", int ownerHalfPoints = 22)
        {
            var document = DocxInlineCompositionTests.ReadMutation("ParagraphShading/flow", mode, false, false, (xml, w, _) =>
            {
                XElement body = xml.Root!.Element(w + "body")!;
                XElement section = body.Element(w + "sectPr")!;
                foreach (var child in body.Elements().Where(child => child != section).ToArray()) child.Remove();
                if (shortPageHeight is int height)
                {
                    section.Element(w + "pgSz")!.SetAttributeValue(w + "h", height * 20);
                    var margins = section.Element(w + "pgMar")!;
                    margins.SetAttributeValue(w + "top", 360);
                    margins.SetAttributeValue(w + "bottom", 360);
                    foreach (string text in new[] { "Earlier line one", "Earlier line two" })
                        section.AddBeforeSelf(new XElement(w + "p", new XElement(w + "pPr",
                            new XElement(w + "spacing", new XAttribute(w + "after", 0))),
                            new XElement(w + "r", new XElement(w + "t", text))));
                }
                XElement Edge(string name) => new(w + name, new XAttribute(w + "val", kind!),
                    new XAttribute(w + "color", color), new XAttribute(w + "sz", size), new XAttribute(w + "space", space));
                XElement? Border(bool admit) => kind is null || !admit ? null :
                    new XElement(w + "pBdr", Edge("bottom"), between ? Edge("between") : null);
                var ownerSpacing = lineRule is null
                    ? new XElement(w + "spacing", new XAttribute(w + "after", 160))
                    : new XElement(w + "spacing", new XAttribute(w + "before", 0), new XAttribute(w + "after", 120),
                        new XAttribute(w + "line", lineSpacing), new XAttribute(w + "lineRule", lineRule));
                section.AddBeforeSelf(new XElement(w + "p",
                    new XElement(w + "pPr", Border(true), ownerSpacing, new XElement(w + "jc", new XAttribute(w + "val", "center"))),
                    new XElement(w + "r", lineRule is null ? null : new XElement(w + "rPr",
                        new XElement(w + "sz", new XAttribute(w + "val", ownerHalfPoints))), new XElement(w + "t", ownerText))));
                section.AddBeforeSelf(new XElement(w + "p",
                    new XElement(w + "pPr", Border(adjacent), new XElement(w + "spacing", new XAttribute(w + "before", 280))),
                    new XElement(w + "r", new XElement(w + "t", "Following line"))));
            });
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
        }
    }

    public static void DocxFittingHeaderBottomBorderKeepsBodyAndRepeatsPaint()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var omitted = Render(mode, null);
            var plain = Render(mode, "nil");
            var bordered = Render(mode, "single");
            var stored = Render(mode, "single", stored: true);
            TestAssert.True(bordered.Select(page => page.Content).SequenceEqual(stored.Select(page => page.Content)),
                "Storing the header paragraph preserves the fitted bottom rule on both pages.");
            TestAssert.Equal(2, plain.Length);
            TestAssert.Equal(plain.Length, bordered.Length);
            for (int pageIndex = 0; pageIndex < plain.Length; pageIndex++)
            {
                var page = bordered[pageIndex];
                var bands = ReadRectangles(page.Content).Where(rect => rect.Color == "CCCCCC").ToArray();
                var band = bands.Single();
                var header = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                    .First(show => show.Text.Contains("Running header", StringComparison.Ordinal));
                TestAssert.Equal(70.56d, band.X);
                TestAssert.Equal(470.88d, band.Width);
                TestAssert.Equal(.48d, band.Height);
                TestAssert.True(band.Y >= page.Height - 72d && band.Y + band.Height < header.Y - 4d,
                    "The complete strip fits between the header text and body margin.");
                TestAssert.Equal(plain[pageIndex].Content, omitted[pageIndex].Content);
                TestAssert.True(TextPositions(plain[pageIndex]).SequenceEqual(TextPositions(page)),
                    "The fitted rule leaves all header and body baselines on their original pages.");
            }
            var crowded = Render(mode, "single", margin: 48);
            var crowdedOmitted = Render(mode, null, margin: 48);
            TestAssert.True(crowded.Select(page => page.Content).SequenceEqual(crowdedOmitted.Select(page => page.Content)),
                "A rule that reaches the body frame keeps the prior paint and body reservation.");
        }

        static IEnumerable<(string Text, double X, double Y)> TextPositions(PdfPage page) =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true).Select(show => (show.Text, show.X, show.Y));

        static PdfPage[] Render(OoxPdfDocxMarkupMode mode, string? kind, int margin = 72, bool stored = false)
        {
            var document = DocxInlineCompositionTests.ReadMutation("ParagraphShading/containers", mode, false, false, (xml, w, _) =>
            {
                XElement? border = kind is null ? null : new XElement(w + "pBdr", new XElement(w + "bottom",
                    new XAttribute(w + "val", kind), new XAttribute(w + "sz", 4), new XAttribute(w + "space", 4),
                    new XAttribute(w + "color", "CCCCCC")));
                var paragraph = new XElement(w + "p", new XElement(w + "pPr", border,
                    new XElement(w + "jc", new XAttribute(w + "val", "right"))),
                    new XElement(w + "r", new XElement(w + "rPr", new XElement(w + "sz", new XAttribute(w + "val", 16))),
                        new XElement(w + "t", "Running header")));
                xml.Root!.ReplaceNodes(stored
                    ? new XElement(w + "customXml", new XAttribute(w + "element", "header"), paragraph)
                    : paragraph);
            }, partOverride: "word/header1.xml", packageChange: zip =>
            {
                XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                var entry = zip.GetEntry("word/document.xml")!;
                XDocument xml;
                using (var stream = entry.Open()) xml = XDocument.Load(stream);
                XElement body = xml.Root!.Element(w + "body")!;
                XElement section = body.Element(w + "sectPr")!;
                foreach (var child in body.Elements().Where(child => child != section).ToArray()) child.Remove();
                section.Element(w + "pgSz")!.ReplaceAttributes(new XAttribute(w + "w", 12240), new XAttribute(w + "h", 15840));
                var pageMargins = section.Element(w + "pgMar")!;
                pageMargins.SetAttributeValue(w + "left", 1440);
                pageMargins.SetAttributeValue(w + "right", 1440);
                pageMargins.SetAttributeValue(w + "top", margin * 20);
                pageMargins.SetAttributeValue(w + "header", 720);
                section.AddBeforeSelf(new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", "First body label"))));
                section.AddBeforeSelf(new XElement(w + "p", new XElement(w + "pPr", new XElement(w + "pageBreakBefore")),
                    new XElement(w + "r", new XElement(w + "t", "Second body label"))));
                entry.Delete();
                using (var stream = zip.CreateEntry("word/document.xml").Open()) xml.Save(stream);
            });
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
        }
    }

    public static void DocxParagraphShadingRetainsDirectAndInheritedStyleValues()
    {
        var document = DocxTests.ReadDocx(Path.Combine(Cases, "flow.docx"), OoxPdfDocxMarkupMode.Final);
        var paragraphs = document.BodyElements.OfType<DocxParagraphElement>().Select(item => item.Paragraph)
            .ToDictionary(paragraph => string.Concat(paragraph.Runs.Select(run => run.Text)));
        TestAssert.Equal("224466", paragraphs["SIZE24"].Shading!.Value.FillHex);
        TestAssert.Equal("222222", paragraphs["INHERITED"].Shading!.Value.FillHex);
        TestAssert.Equal("222222", paragraphs["CLEAR"].Shading!.Value.FillHex);
        TestAssert.True(paragraphs["EMPTY_BEFORE"].Shading is null, "Unshaded paragraphs keep the containing background.");
        TestAssert.Equal(paragraphs["INHERITED"].Shading, paragraphs["INHERITED"].EffectiveProperties.Shading);
    }

    public static void DocxParagraphThemeFillRetainsFooterInkAndPictures()
    {
        const string themePart = "word/theme/theme1.xml";
        const string styleId = "Inherited";
        XNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XDocument theme;
        using (var donor = ZipFile.OpenRead(Path.Combine(Cases, "..", "docx-tables.docx")))
        using (var stream = donor.GetEntry(themePart)!.Open())
            theme = XDocument.Load(stream);
        theme.Descendants(drawing + "clrScheme").Single().Element(drawing + "accent1")!
            .Element(drawing + "srgbClr")!.SetAttributeValue("val", "222222");

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            PdfPage literal = Paint(Read(mode));
            TestAssert.Equal(4, ImagePaintCount(literal));
            TestAssert.Equal(Paint(DocxTests.ReadDocx(Path.Combine(Cases, "objects.docx"), mode)).Content, literal.Content);
            TestAssert.Equal(literal.Content, Paint(Read(mode, "accent1")).Content);
            TestAssert.Equal(literal.Content, Paint(Read(mode, "accent1", inherited: true)).Content);
            TestAssert.Equal(literal.Content, Paint(Read(mode, "accent2", tint: "80")).Content);

            PdfPage Paint(DocxDocument document) =>
                renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
        }

        DocxDocument Read(OoxPdfDocxMarkupMode mode, string? role = null, bool inherited = false, string? tint = null) =>
            DocxInlineCompositionTests.ReadMutation("ParagraphShading/objects", mode, false, false, (footer, _, _) =>
            {
                var paragraph = footer.Root!.Element(w + "p")!;
                paragraph.Element(w + "r")!.Element(w + "rPr")!.Element(w + "color")!.SetAttributeValue(w + "val", "FFFFFF");
                var properties = paragraph.Element(w + "pPr")!;
                var shading = properties.Element(w + "shd")!;
                if (inherited)
                {
                    properties.AddFirst(new XElement(w + "pStyle", new XAttribute(w + "val", styleId)));
                    shading.ReplaceWith(new XElement(w + "shd", new XAttribute(w + "val", "nil")));
                }
                else SetShading(shading, role, tint);
            }, partOverride: "word/footer1.xml", packageChange: zip =>
            {
                EditPart(zip, "word/_rels/document.xml.rels", root => root.Add(
                    new XElement(root.Name.Namespace + "Relationship", new XAttribute("Id", "rIdPublicTheme"),
                        new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"),
                        new XAttribute("Target", "theme/theme1.xml"))));
                EditPart(zip, "[Content_Types].xml", root => root.Add(
                    new XElement(root.Name.Namespace + "Override", new XAttribute("PartName", "/" + themePart),
                        new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.theme+xml"))));
                if (inherited)
                    EditPart(zip, "word/styles.xml", root => SetShading(root.Elements(w + "style")
                        .Single(style => (string?)style.Attribute(w + "styleId") == "Dark").Element(w + "pPr")!
                        .Element(w + "shd")!, role, tint));
                using var output = zip.CreateEntry(themePart).Open();
                theme.Save(output);
            });

        void SetShading(XElement shading, string? role, string? tint)
        {
            shading.SetAttributeValue(w + "fill", role == "accent1" ? "FFFFFF" : "222222");
            shading.SetAttributeValue(w + "themeFill", role);
            shading.SetAttributeValue(w + "themeFillTint", tint);
        }

        static void EditPart(ZipArchive zip, string name, Action<XElement> edit)
        {
            ZipArchiveEntry entry = zip.GetEntry(name)!;
            XDocument document;
            using (var input = entry.Open()) document = XDocument.Load(input);
            edit(document.Root!);
            entry.Delete();
            using var output = zip.CreateEntry(name).Open();
            document.Save(output);
        }
    }

    public static void DocxParagraphShadingPaintsWordColorsAcrossFlowCellsStaticAndMath()
    {
        using var oracle = JsonDocument.Parse(File.ReadAllText(Path.Combine(Cases, "office.json")));
        foreach (var control in oracle.RootElement.GetProperty("Controls").EnumerateArray())
        {
            string input = Path.Combine(Cases, control.GetProperty("Input").GetString()!);
            TestAssert.Equal(control.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
            foreach (var reference in control.GetProperty("References").EnumerateArray())
            {
                var samples = reference.GetProperty("Colors").EnumerateArray().ToArray();
                bool review = reference.GetProperty("Mode").GetString() == "all-word-compatible";
                var mode = review ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final;
                var document = DocxTests.ReadDocx(input, mode);
                var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
                    review ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
                var found = new Dictionary<string, (string Ink, string? Fill)>(StringComparer.Ordinal);
                int pictures = 0;
                bool pictureOnlyBackground = false;
                var pages = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
                foreach (var page in pages)
                {
                    var rectangles = ReadRectangles(page.Content).ToArray();
                    pictures += ImagePaintCount(page);
                    pictureOnlyBackground |= rectangles.Any(rect => rect.Color == "552233");
                    foreach (Match block in Regex.Matches(page.Content, @"(?s)BT\s+(.*?)\s+ET"))
                    {
                        var fragment = new PdfPage(page.Width, page.Height, block.Value, page.Fonts);
                        var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(fragment).ToArray();
                        string text = string.Concat(shows.Select(show => show.Text));
                        foreach (var sample in samples)
                        {
                            string label = sample.GetProperty("Label").GetString()!;
                            if (!text.Contains(label, StringComparison.Ordinal)) continue;
                            var show = shows.First();
                            double y = show.Y + show.Size * .25d;
                            var backing = rectangles.LastOrDefault(rect => show.X + .1d >= rect.X && show.X + .1d <= rect.X + rect.Width &&
                                y >= rect.Y && y <= rect.Y + rect.Height);
                            TestAssert.True(found.TryAdd(label, (DocxAutomaticColorTests.ReadInk(block.Value), backing?.Color)),
                                "Each source label is painted once: " + label);
                        }
                    }
                }
                if (control.GetProperty("Input").GetString() == "objects.docx")
                {
                    TestAssert.Equal(4, pictures);
                    TestAssert.True(pictureOnlyBackground, "A picture-only paragraph retains its own background without a synthetic text glyph.");
                    var pictureText = document.BodyElements.OfType<DocxParagraphElement>().Select(item => item.Paragraph)
                        .Single(paragraph => paragraph.Runs.Any(run => run.Text.StartsWith("PICTURETEXT", StringComparison.Ordinal)));
                    foreach (string? fill in new[] { null, "FFFFFF" })
                    {
                        var replacements = new DocxParagraphReplacements(new Dictionary<DocxParagraph, DocxParagraph>
                        {
                            [pictureText] = pictureText with { Shading = new(fill, "solid", "222222") }
                        }, default);
                        var solidPages = renderer.RenderPagesAsync(replacements.Replace(document), null, default).ToBlockingEnumerable();
                        TestAssert.True(pages.Select(page => page.Content).SequenceEqual(solidPages.Select(page => page.Content)),
                            "A solid foreground reproduces the Word-backed clear fill and its automatic text contrast.");
                    }
                }
                foreach (var sample in samples)
                {
                    string label = sample.GetProperty("Label").GetString()!;
                    TestAssert.True(found.TryGetValue(label, out var actual), "Source content survives paragraph shading: " + label);
                    TestAssert.Equal(sample.GetProperty("Ink").GetString(), actual.Ink);
                    TestAssert.Equal(sample.GetProperty("Fill").GetString(), actual.Fill);
                }
            }
        }
    }

    public static void DocxParagraphShadingUsesSourceIndentsAndFragmentLineBoxes()
    {
        var paragraph = DocxTests.CreateDocxLayoutParagraph(string.Concat(Enumerable.Repeat("word ", 100)), 12d, 18d,
            indent: DocxParagraphIndent.Empty with { LeftPoints = 18d, RightPoints = 36d, FirstLinePoints = 18d }) with
        {
            Shading = new("222222", "clear", null), SpacingAfterPoints = 9d,
            Spacing = DocxParagraphSpacing.Empty with { LineValue = "360", LineRuleValue = "exact", AfterValue = "180" }
        };
        var document = DocxTests.CreateLayoutTestDocument([new DocxParagraphElement(paragraph)]);
        var layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default);
        var lines = layout.Pages.SelectMany(page => page.Items).OfType<DocxTextLineLayout>().ToArray();
        TestAssert.True(layout.Pages.Count > 1 && lines.Length > 2, "A single shaded paragraph must survive page fragmentation.");
        for (int index = 0; index < lines.Length; index++)
        {
            var line = lines[index];
            TestAssert.True(line.ParagraphShadingFrame is not null, "Every placed source line owns its background frame.");
            var frame = line.ParagraphShadingFrame!.Value;
            TestAssert.True(Math.Abs(line.X + frame.OffsetX - (document.MarginLeftPoints + 18d - 1.44d)) < .001d,
                "First-line text indentation cannot narrow the paragraph background.");
            TestAssert.True(Math.Abs(frame.Width - (document.PageWidthPoints - document.MarginLeftPoints - document.MarginRightPoints - 18d - 36d + 2.88d)) < .001d,
                "The container width and paragraph indents own the background extent.");
            TestAssert.True(Math.Abs(frame.Height - 18d) < .001d,
                "A terminal paragraph keeps after-spacing outside every fragment background.");
        }
    }

    public static void DocxParagraphShadingSpacingFollowsPlacedContainerBoundaries()
    {
        using var afterOracle = JsonDocument.Parse(File.ReadAllText(Path.Combine(Cases, "spacing-office.json")));
        using var beforeOracle = JsonDocument.Parse(File.ReadAllText(Path.Combine(Cases, "before-office.json")));
        var controls = afterOracle.RootElement.GetProperty("Controls").EnumerateArray().Select(control => (Control: control, Before: false))
            .Concat(beforeOracle.RootElement.GetProperty("Controls").EnumerateArray().Select(control => (Control: control, Before: true)));
        foreach (var source in controls.GroupBy(entry => entry.Control.GetProperty("Input").GetString()!, StringComparer.Ordinal))
        {
            string input = Path.Combine(Cases, source.Key);
            string inputHash = Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input)));
            foreach (var (control, _) in source)
            {
                TestAssert.Equal(control.GetProperty("InputSha256").GetString(), inputHash);
            }

            var document = DocxTests.ReadDocx(input, OoxPdfDocxMarkupMode.Final);
            var layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default);
            var lines = layout.Pages.SelectMany(page => page.Items.OfType<DocxTextLineLayout>()
                .Concat(page.StaticTextLines)
                .Concat(page.Items.OfType<DocxTableRowLayout>().SelectMany(row => row.Cells).SelectMany(cell => cell.TextLines)))
                .ToArray();
            foreach (var (control, before) in source)
            foreach (var sample in control.GetProperty("Samples").EnumerateArray())
            {
                if (before)
                    CheckShadedBeforeSpacing(sample, lines);
                else
                    CheckShadedAfterSpacing(sample, lines);
            }
        }
    }

    private static void CheckShadedAfterSpacing(JsonElement sample, IReadOnlyList<DocxTextLineLayout> lines)
    {
        string label = sample.GetProperty("Label").GetString()!;
        var line = lines.Single(line => line.Text.Trim() == label);
        TestAssert.True(line.ParagraphShadingFrame is not null && line.LineHeight is not null,
            "The placed line retains its paragraph paint frame: " + label);
        double paintedAfter = line.ParagraphShadingFrame!.Value.Height - line.LineHeight!.Value;
        TestAssert.True(Math.Abs(paintedAfter - sample.GetProperty("PaintedAfterSpacing").GetDouble()) < .001d,
            "Word paints after-spacing only towards an adjacent shaded paragraph in the same container: " + label);
    }

    private static void CheckShadedBeforeSpacing(JsonElement sample, IReadOnlyList<DocxTextLineLayout> lines)
    {
        string label = sample.GetProperty("Label").GetString()!;
        var first = lines.Single(line => line.SourceLineIndex == 0 && line.Text.TrimStart().StartsWith(label, StringComparison.Ordinal));
        foreach (var line in lines.Where(line => ReferenceEquals(line.SourceParagraph, first.SourceParagraph)))
        {
            double expected = ReferenceEquals(line, first) ? sample.GetProperty("PaintedBeforeSpacing").GetDouble() : 0d;
            TestAssert.True(line.ParagraphShadingFrame is not null && line.LineHeight is not null,
                "Each supported source line retains its paragraph background: " + label);
            double extra = line.ParagraphShadingFrame!.Value.Height - line.LineHeight!.Value;
            TestAssert.True(Math.Abs(extra - expected) < .001d,
                "Only the first placed line joins excess spacing to a shaded predecessor in the same container: " + label);
        }
    }

    public static void DocxParagraphShadingBeforeSpacingPreservesPictureAndMathContainers()
    {
        var pictures = DocxTests.ReadDocx(Path.Combine(Cases, "objects.docx"), OoxPdfDocxMarkupMode.Final);
        var picture = pictures.BodyElements.OfType<DocxParagraphElement>().Select(item => item.Paragraph)
            .Single(p => p.Images.Count == 1 && p.Runs.All(run => run.Text.Length == 0));
        var math = DocxTests.ReadDocx(Path.Combine(Cases, "containers.docx"), OoxPdfDocxMarkupMode.Final)
            .BodyElements.OfType<DocxParagraphElement>().Select(item => item.Paragraph).Single(p => p.Equations.Count != 0);
        var previous = DocxTests.CreateDocxLayoutParagraph("PRECEDING", 12d, 13.8d) with
        {
            Shading = new("224466", "clear", null), SpacingAfterPoints = 18d,
            Spacing = DocxParagraphSpacing.Empty with { AfterValue = "360" }
        };
        foreach (var source in new[] { picture, math })
        foreach (bool inCell in new[] { false, true })
        {
            var rectangles = new List<PaintRectangle>();
            foreach (double before in new[] { 18d, 24d })
            {
                var paragraph = source with { Shading = new("552233", "clear", null), SpacingBeforePoints = before,
                    Spacing = source.Spacing with { BeforeValue = (before * 20d).ToString(CultureInfo.InvariantCulture) } };
                var cell = new DocxTableCell([previous, paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
                var table = new DocxTable(null, [120d], [new DocxTableRow([cell], 90d)]);
                var document = inCell ? DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)])
                    : DocxTests.CreateLayoutTestDocument([new DocxParagraphElement(previous), new DocxParagraphElement(paragraph)]);
                var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: source.Equations.Count != 0),
                    OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
                var pages = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
                TestAssert.Equal(source.Images.Count, pages.Sum(ImagePaintCount));
                rectangles.Add(pages.SelectMany(page => ReadRectangles(page.Content)).Single(rect => rect.Color == "552233"));
            }
            TestAssert.True(Math.Abs(rectangles[1].Height - rectangles[0].Height - 6d) < .001d,
                "Picture/math backgrounds include the same six-point excess spacing as prose.");
            TestAssert.True(Math.Abs(rectangles[1].Y + rectangles[1].Height - rectangles[0].Y - rectangles[0].Height) < .001d,
                "The shared background stays joined to the predecessor while its source object moves down.");
        }
    }

    public static void DocxParagraphShadingChangesPaintWithoutChangingTextGeometry()
    {
        var document = DocxTests.ReadDocx(Path.Combine(Cases, "flow.docx"), OoxPdfDocxMarkupMode.Final);
        var replacements = document.BodyElements.OfType<DocxParagraphElement>().Select(item => item.Paragraph)
            .ToDictionary(paragraph => paragraph, paragraph => paragraph with { Shading = null });
        var replace = new DocxParagraphReplacements(replacements, default);
        var plain = document with { BodyElements = replace.ReplaceElements(document.BodyElements) };
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var shadedPages = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
        var plainPages = renderer.RenderPagesAsync(plain, null, default).ToBlockingEnumerable().ToArray();
        TestAssert.Equal(plainPages.Length, shadedPages.Length);
        for (int page = 0; page < shadedPages.Length; page++)
        {
            var shaded = shadedPages[page];
            TestAssert.True(DocxCommentsTests.ReadEmbeddedGlyphTextShows(shaded).Select(show => (show.Text, show.Size, show.X, show.Y))
                .SequenceEqual(DocxCommentsTests.ReadEmbeddedGlyphTextShows(plainPages[page]).Select(show => (show.Text, show.Size, show.X, show.Y))),
                "Paragraph shading cannot change text, fonts, placement or pagination.");
            int firstText = shaded.Content.IndexOf("BT", StringComparison.Ordinal);
            TestAssert.True(ReadRectangles(shaded.Content).All(rect => rect.Position < firstText),
                "Paragraph backgrounds paint before glyphs so exact/overlapping lines cannot erase ink.");
        }
    }

    public static void DocxParagraphShadingSurvivesPictureOnlyCellPlacement()
    {
        var source = DocxTests.ReadDocx(Path.Combine(Cases, "objects.docx"), OoxPdfDocxMarkupMode.Final);
        var paragraph = source.BodyElements.OfType<DocxParagraphElement>().Select(item => item.Paragraph)
            .Single(p => p.Images.Count == 1 && p.Runs.All(run => run.Text.Length == 0));
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var table = new DocxTable(null, [120d], [new DocxTableRow([cell], 60d)]);
        foreach (var document in new[] {
            DocxTests.CreateLayoutTestDocument([new DocxParagraphElement(paragraph)]),
            DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]) })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(),
                OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
            var pages = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(1, pages.Sum(ImagePaintCount));
            TestAssert.True(pages.SelectMany(page => ReadRectangles(page.Content)).Any(rect => rect.Color == "552233"),
                "Moving a supported picture-only paragraph into a cell must preserve its background and picture.");
        }
    }

    private static int ImagePaintCount(PdfPage page) => Regex.Matches(page.Content, @"/(?<name>[^\s/]+) Do")
        .Count(match => page.Images.Any(image => image.ResourceName == match.Groups["name"].Value));

    internal sealed record PaintRectangle(string Color, double X, double Y, double Width, double Height, int Position);

    private static PaintRectangle[] ReadBorderRectangles(PdfPage page, string color = "1E2761")
    {
        var first = ReadRectangles(page.Content).SingleOrDefault(rect => rect.Color == color);
        if (first is null) return [];

        // The painter sets the fill color once for the complete border.
        int start = page.Content.IndexOf('\n', first.Position) + 1;
        return Regex.Matches(page.Content[start..], @"\G([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) re f\r?\n")
            .Select(match => new PaintRectangle(first.Color, Number(1, match), Number(2, match), Number(3, match), Number(4, match), start + match.Index))
            .OrderBy(band => band.Y).ToArray();

        static double Number(int index, Match match) => double.Parse(match.Groups[index].Value, CultureInfo.InvariantCulture);
    }

    internal static IEnumerable<PaintRectangle> ReadRectangles(string content)
    {
        foreach (Match match in Regex.Matches(content,
            @"(?m)^(?<r>[\d.]+)(?: (?<g>[\d.]+) (?<b>[\d.]+))? (?<op>rg|g)\r?\n(?<x>[-\d.]+) (?<y>[-\d.]+) (?<w>[-\d.]+) (?<h>[-\d.]+) re f\r?$"))
        {
            double Read(string name) => double.Parse(match.Groups[name].Value, CultureInfo.InvariantCulture);
            byte red = (byte)Math.Round(Read("r") * 255d);
            bool gray = match.Groups["op"].Value == "g";
            byte green = gray ? red : (byte)Math.Round(Read("g") * 255d);
            byte blue = gray ? red : (byte)Math.Round(Read("b") * 255d);
            yield return new($"{red:X2}{green:X2}{blue:X2}", Read("x"), Read("y"), Read("w"), Read("h"), match.Index);
        }
    }
}
