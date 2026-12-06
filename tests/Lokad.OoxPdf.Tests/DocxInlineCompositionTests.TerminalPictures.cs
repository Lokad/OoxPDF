using System.Xml.Linq;
using System.Globalization;
using System.Text.RegularExpressions;
using Lokad.OoxPdf.Docx;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxTerminalInlinePicturesRetainCompleteFramesAcrossContainersAndRuns()
    {
        foreach (string container in new[] { "body", "cell" })
        foreach (bool mathFont in new[] { false, true })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (var (width, pictures, prefixLength) in new[] { (24, 1, 100), (240, 1, 100), (88, 2, 80), (88, 2, 100) })
        foreach (bool trailingSpace in new[] { false, true })
        foreach (bool merge in new[] { false, true })
        {
            var source = ReadTerminalPicture(container, mode, width, trailingSpace, merge, pictures, prefixLength);
            var renderer = PictureRunBoundaryRenderer(mode, mathFont);
            var pages = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            var page = pages.Single(page => page.Images.Count != 0);
            var frames = Regex.Matches(page.Content,
                @"(?<Width>[-\d.]+) 0 0 (?<Height>[-\d.]+) (?<X>[-\d.]+) (?<Y>[-\d.]+) cm\s+/Im\d+ Do");
            TestAssert.Equal(pictures, frames.Count);
            foreach (Match frame in frames)
            {
                double Number(string name) => double.Parse(frame.Groups[name].Value, CultureInfo.InvariantCulture);
                TestAssert.True(Number("X") >= source.MarginLeftPoints - .001d &&
                    Number("X") + Number("Width") <= page.Width - source.MarginRightPoints + .001d &&
                    Number("Y") >= 0d && Number("Y") + Number("Height") <= page.Height,
                    "Fitting pictures stay visible when no following word triggers wrapping, including adjacent drawings.");
                TestAssert.True(Math.Abs(Number("Width") - width) < .001d && Math.Abs(Number("Height") - 18d) < .001d,
                    "Wrapping preserves the authored picture dimensions.");
            }
            string text = string.Concat(pages.Select(DocxPageFootnoteNumberingTests.DecodeText));
            TestAssert.Contains("Before", text);
            TestAssert.Contains(new string('i', prefixLength), text);
            using var cancellation = new CancellationTokenSource(); cancellation.Cancel();
            TestAssert.Throws<OperationCanceledException>(() => renderer.RenderPagesAsync(source, null,
                cancellation.Token).ToBlockingEnumerable().ToArray());
        }
    }

    public static void DocxTerminalInlinePicturesKeepExistingUnfitWidthFallback()
    {
        foreach (bool mathFont in new[] { false, true })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var source = ReadTerminalPicture("body", mode, 600, trailingSpace: false, merge: false);
            var page = PictureRunBoundaryRenderer(mode, mathFont).RenderPagesAsync(source, null, default)
                .ToBlockingEnumerable().Single();
            var frame = ReadPictureRangeFrame(page);
            var before = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true)
                .Single(show => show.Text.StartsWith("Before", StringComparison.Ordinal));
            // The source object cannot fit either line. Its existing bounded
            // fit/placement remains until independently qualified, rather than
            // repeatedly moving an oversized object to another empty row.
            TestAssert.True(frame.X > before.X + .001d &&
                frame.Width <= source.PageWidthPoints - source.MarginLeftPoints - source.MarginRightPoints + .001d,
                "An oversized source retains its established bounded fallback.");
        }
    }

    public static void DocxPlainInlinePictureFitUsesWholeTwipHeight()
    {
        foreach (var (extent, height, pictureLine, bottomMargin, imagePage) in new[]
        {
            // An exact 698.45pt slot, the largest extent in that twip,
            // and the first extent in the following twip.
            (8_870_315, 698.45d, 240, 1143, 1),
            (8_870_949, 698.45d, 240, 1143, 1),
            (8_870_950, 698.50d, 240, 1143, 2),
            (8_870_315, 698.45d, 240, 1144, 2),
            // At 1.15 spacing the 12pt default contributes 1.8pt of leading.
            (8_870_315, 698.45d, 276, 1107, 1),
            (8_870_315, 698.45d, 276, 1108, 2)
        })
        {
            var mode = OoxPdfDocxMarkupMode.Final;
            var source = ReadMutation("docx-picture-rotated-raster", mode, false, false, (xml, w, _) =>
            {
                XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
                XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
                var paragraph = xml.Descendants(w + "p").Single();
                var runs = paragraph.Elements(w + "r").ToArray();
                var drawing = runs[1].Element(w + "drawing")!;
                drawing.Descendants(a + "xfrm").Single().Attribute("rot")!.Remove();
                foreach (var size in drawing.Descendants().Where(node => node.Name == a + "ext" || node.Name == wp + "extent"))
                    size.SetAttributeValue("cy", extent);
                // Put the label on a fixed-height line so the remaining capacity
                // can be set independently of the resolved face.
                paragraph.AddBeforeSelf(new XElement(w + "p", LineSpacing(309, "exact"), new XElement(runs[0])));
                paragraph.ReplaceNodes(LineSpacing(pictureLine, "auto"), runs[1]);
                xml.Descendants(w + "pgSz").Single().SetAttributeValue(w + "h", 16838);
                var margins = xml.Descendants(w + "pgMar").Single();
                margins.SetAttributeValue(w + "top", 1417);
                margins.SetAttributeValue(w + "bottom", bottomMargin);

                XElement LineSpacing(int line, string rule) => new(w + "pPr", new XElement(w + "spacing",
                    new XAttribute(w + "before", 0), new XAttribute(w + "after", 0),
                    new XAttribute(w + "line", line), new XAttribute(w + "lineRule", rule)));
            });
            var pages = PictureRunBoundaryRenderer(mode, mathFont: false).RenderPagesAsync(source, null, default)
                .ToBlockingEnumerable().ToArray();
            var withImage = pages.Single(page => page.Images.Count != 0);
            TestAssert.True(Array.IndexOf(pages, withImage) + 1 == imagePage,
                $"The {extent} EMU picture at line spacing {pictureLine} and bottom margin {bottomMargin} belongs to page {imagePage}.");
            var frame = ReadPictureRangeFrame(withImage);
            TestAssert.True(Math.Abs(frame.Height - height) < .001d,
                $"The {extent} EMU picture uses {height}pt for paint and page fit.");
            TestAssert.True(frame.Y >= source.MarginBottomPoints - .001d,
                "Admitted pictures retain their complete paint above the page limit.");
        }
    }

    private static DocxDocument ReadTerminalPicture(string container, OoxPdfDocxMarkupMode mode,
        int width, bool trailingSpace, bool merge, int pictures = 1, int prefixLength = 100) => ReadMutation("docx-picture-rotated-raster", mode, false, false,
        (xml, w, _) =>
        {
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
            var paragraph = xml.Descendants(w + "p").Single();
            var runs = paragraph.Elements(w + "r").ToArray();
            runs[0].Element(w + "t")!.Value = "Before " + new string('i', prefixLength) + " ";
            var drawing = runs[1].Element(w + "drawing")!;
            drawing.Descendants(a + "xfrm").Single().Attribute("rot")!.Remove();
            foreach (var extent in drawing.Descendants().Where(node => node.Name == a + "ext" || node.Name == wp + "extent"))
            {
                extent.SetAttributeValue("cx", width * 12700);
                extent.SetAttributeValue("cy", 18 * 12700);
            }
            if (trailingSpace) runs[2].Element(w + "t")!.Value = " ";
            else runs[2].Remove();
            for (int index = 1; index < pictures; index++)
            {
                var sibling = new XElement(runs[1]);
                sibling.Descendants(wp + "docPr").Single().SetAttributeValue("id", index + 1);
                runs[1].AddAfterSelf(sibling);
            }
            if (merge) MergePictureRuns(paragraph, w);
            if (container == "cell") paragraph.ReplaceWith(new XElement(w + "tbl",
                new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", "9360"))),
                new XElement(w + "tr", new XElement(w + "tc", new XElement(paragraph)))));
        });
}
