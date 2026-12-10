using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class PortableRenderingTests
{
    public static void PortableRenderingWordCharacterScaleChangesWidthAcrossRunSplits()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var baseline = Paint("100", split: false);
            foreach (var (percent, factor) in new[] { ("66%", .66d), ("150", 1.5d) })
            {
                var scaled = Paint(percent, split: false);
                var split = Paint(percent, split: true);
                for (int i = 0; i < scaled.Count; i++)
                {
                    AssertSamePaintOrigin(scaled[i], split[i]);
                    TestAssert.Equal(baseline[i].Origin.Y, scaled[i].Origin.Y);
                    TestAssert.Equal(baseline[i].Size, scaled[i].Size);
                }
                TestAssert.True(Math.Abs(scaled[0].Ink.Width - baseline[0].Ink.Width * factor) < .01d &&
                    Math.Abs(scaled[0].Ink.Height - baseline[0].Ink.Height) < .01d,
                    "The authored scale changes glyph outline width and preserves its height.");
                const double tracking = 2d;
                double paintedStep = scaled[1].Origin.X - scaled[0].Origin.X;
                double naturalStep = baseline[1].Origin.X - baseline[0].Origin.X - tracking;
                double paintedFollower = scaled[^1].Origin.X - scaled[0].Origin.X;
                double naturalFollower = baseline[^1].Origin.X - baseline[0].Origin.X - 4 * tracking;
                TestAssert.True(Math.Abs(paintedStep - (naturalStep * factor + tracking)) < .02d &&
                    Math.Abs(paintedFollower - (naturalFollower * factor + 4 * tracking)) < .02d,
                    "Positioned glyphs and the unscaled follower share the measured width and physical tracking.");
                TestAssert.True(Math.Abs(baseline[^1].Ink.Width - scaled[^1].Ink.Width) < .01d,
                    "The following run has its own character scale.");
            }

            IReadOnlyList<(System.Numerics.Vector2 Origin, double Size, PdfRectangle Ink)> Paint(string scale, bool split)
            {
                var source = DocxInlineCompositionTests.ReadMutation("Composition/report", mode, false, false, (xml, w, _) =>
                {
                    var body = xml.Root!.Element(w + "body")!;
                    body.Elements().Where(e => e.Name != w + "sectPr").Remove();
                    body.AddFirst(new XElement(w + "p",
                        split ? new[] { Run("HH", scale), Run("HH", scale) } : [Run("HHHH", scale)], Run("Q")));

                    XElement Run(string text, string? width = null) =>
                        new(w + "r", new XElement(w + "rPr",
                            new XElement(w + "sz", new XAttribute(w + "val", 24)),
                            width is null ? null : new XElement(w + "w", new XAttribute(w + "val", width)),
                            width is null ? null : new XElement(w + "spacing", new XAttribute(w + "val", 40))),
                            new XElement(w + "t", text));
                });
                return ReadPaintedSourceLabel(RenderAlignmentProbe(source, mode).Single(), "HHHHQ");
            }
        }
    }

    public static void PortableRenderingInheritedWordCharacterScaleReachesBodyCellAndHeader()
    {
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = new DocxRenderer(new PinnedResolver(), mode, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var baseline = Render(null);
        var scaled = Render("150");
        foreach (string text in new[] { "BODY", "CELL", "HEADER" })
        {
            var original = ReadPaintedSourceLabel(baseline, text);
            var other = ReadPaintedSourceLabel(scaled, text);
            TestAssert.Equal(original.Count, other.Count);
            TestAssert.True(Math.Abs(other[0].Ink.Width - original[0].Ink.Width * 1.5d) < .01d &&
                Math.Abs(other[0].Ink.Height - original[0].Ink.Height) < .01d,
                "Inherited character scaling reaches each ordinary paragraph paint path.");
            double natural = original[^1].Origin.X - original[0].Origin.X;
            double measured = other[^1].Origin.X - other[0].Origin.X;
            TestAssert.True(Math.Abs(measured - natural * 1.5d) < .02d,
                "Each owner measures the same scale used to paint its text.");
        }

        PdfPage Render(string? percent) => renderer.RenderPagesAsync(
            DocxTextTests.ReadRunStyleProvenanceSource("implicit", null, mode, percent), null, default)
            .ToBlockingEnumerable().Single();
    }

    public static void PortableRenderingWordRunFitSharesWidthAndKeepsGlyphHeight()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var baseline = Render(false, true);
            var fitted = Render(true, true);
            var joined = Render(true, false);
            var wrapped = Render(true, true, wrapStoredContent: true);
            TestAssert.Equal(fitted.Content, wrapped.Content);

            var wideBefore = ReadPaintedSourceLabel(baseline, "HH:");
            var wideAfter = ReadPaintedSourceLabel(fitted, "HH:");
            var narrowBefore = ReadPaintedSourceLabel(baseline, "MMMMMM;");
            var narrowAfter = ReadPaintedSourceLabel(fitted, "MMMMMM;");
            var narrowJoined = ReadPaintedSourceLabel(joined, "MMMMMM;");
            TestAssert.True(Math.Abs(wideAfter[^1].Origin.X - wideAfter[0].Origin.X - 36d) < .02d,
                "The next run starts at the expanded end of one group.");
            TestAssert.True(Math.Abs(narrowAfter[^1].Origin.X - narrowAfter[0].Origin.X - 24d) < .02d,
                "Adjacent omitted IDs share one compressed target and the next run starts at its end.");
            TestAssert.True(wideAfter[1].Origin.X > wideBefore[1].Origin.X &&
                Math.Abs(wideAfter[1].Ink.Width - wideBefore[1].Ink.Width) < .01d,
                "Expansion increases the interior gap while preserving outline width.");
            TestAssert.True(narrowAfter[0].Ink.Width < narrowBefore[0].Ink.Width &&
                Math.Abs(narrowAfter[0].Ink.Height - narrowBefore[0].Ink.Height) < .01d,
                "Compression narrows the painted outline at its original font height.");
            for (int i = 0; i < narrowAfter.Count; i++)
                AssertSamePaintOrigin(narrowAfter[i], narrowJoined[i]);
            TestAssert.Equal(narrowBefore[0].Origin.Y, narrowAfter[0].Origin.Y);
            AssertSamePaintOrigin(ReadPaintedSourceLabel(baseline, "UNTOUCHED")[0],
                ReadPaintedSourceLabel(fitted, "UNTOUCHED")[0]);

            PdfPage Render(bool fit, bool split, bool wrapStoredContent = false) =>
                RenderAlignmentProbe(DocxInlineCompositionTests.ReadMutation("Composition/report", mode, false, false,
                    (xml, w, _) =>
                    {
                        var body = xml.Root!.Element(w + "body")!;
                        body.Elements().Where(element => element.Name != w + "sectPr").Remove();
                        var wide = Run("HH", 720, 1);
                        var wideParagraph = new XElement(w + "p", wrapStoredContent
                            ? new XElement(w + "sdt", new XElement(w + "sdtPr", new XElement(w + "richText")),
                                new XElement(w + "sdtContent", wide))
                            : wide, Run(":"));
                        var narrowParagraph = new XElement(w + "p",
                            split ? new[] { Run("MMM", 480), Run("MMM", 480) } : [Run("MMMMMM", 480)], Run(";"));
                        body.AddFirst(wideParagraph, wrapStoredContent
                            ? new XElement(w + "customXml", new XAttribute(w + "element", "Fitted"),
                                new XAttribute(w + "uri", "urn:ooxpdf:test"), narrowParagraph)
                            : narrowParagraph, new XElement(w + "p", Run("UNTOUCHED")));

                        XElement Run(string text, int? twips = null, int? id = null) =>
                            new(w + "r", new XElement(w + "rPr",
                                new XElement(w + "sz", new XAttribute(w + "val", 24)),
                                fit && twips is { } width ? new XElement(w + "fitText", new XAttribute(w + "val", width),
                                    id is { } group ? new XAttribute(w + "id", group) : null) : null),
                                new XElement(w + "t", text));
                    }), mode).Single();
        }
    }
}
