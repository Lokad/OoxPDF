using System.Xml.Linq;
using Lokad.OoxPdf.Docx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PortableRenderingTests
{
    public static void PortableRenderingWordRunFitSharesWidthAndKeepsGlyphHeight()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var baseline = Render(false, true);
            var fitted = Render(true, true);
            var joined = Render(true, false);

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

            Lokad.OoxPdf.Pdf.PdfPage Render(bool fit, bool split) =>
                RenderAlignmentProbe(DocxInlineCompositionTests.ReadMutation("Composition/report", mode, false, false,
                    (xml, w, _) =>
                    {
                        var body = xml.Root!.Element(w + "body")!;
                        body.Elements().Where(element => element.Name != w + "sectPr").Remove();
                        body.AddFirst(
                            new XElement(w + "p", Run("HH", 720, 1), Run(":")),
                            new XElement(w + "p", split ? new[] { Run("MMM", 480), Run("MMM", 480) } : [Run("MMMMMM", 480)],
                                Run(";")),
                            new XElement(w + "p", Run("UNTOUCHED")));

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
