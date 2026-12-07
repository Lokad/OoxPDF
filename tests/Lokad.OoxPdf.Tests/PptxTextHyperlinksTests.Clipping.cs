using System.Xml.Linq;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxTextHyperlinksTests
{
    public static void PptxRunHyperlinksKeepVisibleHorizontalAndSlideCrops()
    {
        foreach (var (left, clips, missing) in new[] {
            (72d, true, false), (72d, true, true),
            (72d, false, false), (72d, false, true),
            (715d, true, false), (750d, true, false) })
        {
            var page = RenderCroppedRunLink(left, clips, "", missing);
            if (left >= 720d)
            {
                TestAssert.Equal(0, page.Annotations.Count);
                continue;
            }
            TestAssert.True(page.Annotations.Count > 0, "Visible linked text retains navigation.");
            if (!clips)
            {
                TestAssert.True(page.Annotations.Max(link => link.X + link.Width) > left + 18d,
                    "Authored horizontal overflow retains the links on visible overflow text.");
                continue;
            }
            var annotation = page.Annotations.Single();
            TestAssert.True(Math.Abs(annotation.X - left) < .001d &&
                Math.Abs(annotation.Width - Math.Min(18d, 720d - left)) < .001d,
                "Navigation ends at the authored horizontal clip and physical slide edge.");
            TestAssert.Equal("https://example.invalid/cropped", annotation.Uri);
        }
    }

    public static void PptxTransformedRunHyperlinksStayInsidePhysicalPaintClips()
    {
        foreach (string transform in new[] { "flipH=\"1\"", "flipV=\"1\"", "rot=\"2700000\"" })
        {
            var page = RenderCroppedRunLink(72d, true, transform, missing: false);
            var frames = DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
                .Where(frame => frame.Block.StartsWith("BT", StringComparison.Ordinal)).ToArray();
            TestAssert.True(frames.Length > 0 && page.Annotations.Count > 0, "The transformed crop keeps visible paint and a link.");
            foreach (var link in page.Annotations)
                TestAssert.True(frames.Any(frame => link.X >= frame.Clip.X - .001d && link.Y >= frame.Clip.Y - .001d &&
                    link.X + link.Width <= frame.Clip.X + frame.Clip.Width + .001d &&
                    link.Y + link.Height <= frame.Clip.Y + frame.Clip.Height + .001d),
                    "Each navigation rectangle stays inside an independently read physical paint clip.");
        }
    }

    public static void PptxOrthogonalTextClipsKeepAuthoredSourceInkAndLinks()
    {
        foreach (string transform in new[] { "", "rot=\"5400000\"", "rot=\"10800000\"", "rot=\"16200000\"" })
        {
            var page = RenderCroppedRunLink(72d, true, transform, missing: false, text: "ABCDEF");
            // A fits in the authored 18pt crop. Following letters retain their
            // authored crop; encoded/extractable text alone cannot establish ink.
            var first = PortableRenderingTests.ReadPaintedSourceLabel(page, "A").Single();
            TestAssert.True(first.Ink.Width > 0 && first.Ink.Height > 0, "A supported source glyph survives exact rectangular placement.");
            var link = page.Annotations.Single();
            TestAssert.True(first.Ink.X >= link.X - .001d && first.Ink.Y >= link.Y - .001d &&
                first.Ink.X + first.Ink.Width <= link.X + link.Width + .001d &&
                first.Ink.Y + first.Ink.Height <= link.Y + link.Height + .001d,
                "The resulting navigation frame covers the same visible glyph.");
        }
    }

    public static void PptxVerticalClipRetainsExplicitHorizontalOverflowInkAndLinks()
    {
        const string label = "ABCDEF";
        foreach (string transform in new[] { "", "rot=\"5400000\"" })
        {
            var page = RenderCroppedRunLink(72d, false, transform, missing: false, text: label, clipVertically: true);
            var padded = RenderCroppedRunLink(72d, false, transform, missing: false, text: label,
                clipVertically: true, horizontalOverflow: " &#x9;overflow&#xD;&#xA; ");
            TestAssert.Equal(page.Content, padded.Content);
            TestAssert.True(page.Annotations.SequenceEqual(padded.Annotations),
                "XML token whitespace preserves the horizontal overflow links.");
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, label);
            TestAssert.Equal(label.Length, glyphs.Count);
            TestAssert.DoesNotContain("LOWER LINE", DocxPageFootnoteNumberingTests.DecodeText(page));
            var last = glyphs.Last().Ink;
            TestAssert.True(page.Annotations.Any(link => link.Uri == "https://example.invalid/cropped" &&
                last.X >= link.X - .001d && last.Y >= link.Y - .001d &&
                last.X + last.Width <= link.X + link.Width + .001d &&
                last.Y + last.Height <= link.Y + link.Height + .001d),
                "The horizontal overflow carries its visible link through the vertical crop and shape transform.");
        }
    }

    public static void PptxAnchorCenterMovesThePaintedBlockAndItsLink()
    {
        foreach (string wrap in new[] { "square", "none" })
        foreach (var (alignment, direction) in new[] { ("l", 1), ("ctr", 0), ("r", -1) })
        {
            var (absent, beforeLayout) = Render(alignment, wrap, "");
            PdfPage disabled = Render(alignment, wrap, "anchorCtr=\"0\"").Page;
            TestAssert.Equal(absent.Content, disabled.Content);
            TestAssert.True(absent.Annotations.SequenceEqual(disabled.Annotations), "Disabled centering preserves the link.");
            var (centered, afterLayout) = Render(alignment, wrap, "anchorCtr=\"1\"");
            var before = DocxCommentsTests.ReadEmbeddedGlyphTextShows(absent).ToArray();
            var after = DocxCommentsTests.ReadEmbeddedGlyphTextShows(centered).ToArray();
            TestAssert.Equal("I|Wwwwwwwwww|Mmm", string.Join('|', after.Select(show => show.Text)));
            TestAssert.True(before.Select(show => show.Y).SequenceEqual(after.Select(show => show.Y)), "Centering only moves text horizontally.");
            double shift = after[0].X - before[0].X;
            TestAssert.Equal(direction, Math.Sign(shift));
            TestAssert.True(before.Zip(after).All(pair => Math.Abs(pair.Second.X - pair.First.X - shift) < .002d),
                "Each line moves with the whole block and keeps its relative alignment.");
            for (int line = 0; line < after.Length; line++)
            {
                var beforeLine = beforeLayout.Frames.Single().Paragraphs[line].Lines.Single();
                var afterLine = afterLayout.Frames.Single().Paragraphs[line].Lines.Single();
                TestAssert.True(Math.Abs(afterLine.StartX - beforeLine.StartX - shift) < .002d &&
                    Math.Abs(afterLine.EndX - beforeLine.EndX - shift) < .002d &&
                    Math.Abs(afterLine.NaturalEndX - beforeLine.NaturalEndX - shift) < .002d,
                    "The inspected line bounds move with painted text.");
                var span = afterLine.Spans.Single();
                TestAssert.True(Math.Abs(span.X - after[line].X) < .002d && span.Atoms.Single().X == span.X,
                    "The inspected span and atom agree with the PDF text position.");
            }
            if (direction == 0) TestAssert.Equal(absent.Content, centered.Content);
            else
            {
                var centeredLine = DocxCommentsTests.ReadEmbeddedGlyphTextShows(Render("ctr", wrap, "").Page).ElementAt(1);
                TestAssert.Equal(centeredLine.X, after[1].X);
            }
            TestAssert.Contains("72 0 432 540 re W* n", centered.Content);
            PdfLinkAnnotation originalLink = absent.Annotations.Single();
            PdfLinkAnnotation movedLink = centered.Annotations.Single();
            TestAssert.Equal("https://example.invalid/centered-block", movedLink.Uri);
            TestAssert.True(Math.Abs(movedLink.X - originalLink.X - shift) < .002d, "The link moves with the text.");
            TestAssert.Equal(originalLink.Y, movedLink.Y);
            TestAssert.True(Math.Abs(originalLink.Width - movedLink.Width) < .002d, "Translation preserves the link width.");
            var glyph = PortableRenderingTests.ReadPaintedSourceLabel(centered, "I").Single().Ink;
            TestAssert.True(glyph.X >= movedLink.X - .002d &&
                glyph.X + glyph.Width <= movedLink.X + movedLink.Width + .002d, "The link covers the visible glyph.");
            if (alignment != "l") continue;

            foreach (var groupOffset in new[] { (0, 0), (76200, 127000) })
            {
                PdfPage grouped = Render(alignment, wrap, "anchorCtr=\"1\"", groupOffset).Page;
                foreach (string label in new[] { "I", "Wwwwwwwwww", "Mmm" })
                {
                    TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(centered, label)
                        .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(grouped, label)),
                        $"A translation-only group preserves the complete painted geometry of {label}.");
                }
                TestAssert.Contains("72 0 432 540 re W* n", grouped.Content);
                TestAssert.Equal(movedLink, grouped.Annotations.Single());
            }
        }

        static (PdfPage Page, PptxTextLayoutSnapshot Layout) Render(string alignment, string wrap, string center,
            (int X, int Y)? groupOffset = null)
        {
            var parts = RunLinkPackageParts($$"""
                <a:p><a:pPr algn="{{alignment}}"/><a:r><a:rPr sz="1800"><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>I</a:t></a:r></a:p>
                <a:p><a:pPr algn="{{alignment}}"/><a:r><a:rPr sz="1800"/><a:t>Wwwwwwwwww</a:t></a:r></a:p>
                <a:p><a:pPr algn="{{alignment}}"/><a:r><a:rPr sz="1800"/><a:t>Mmm</a:t></a:r></a:p>
                """,
                """<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/centered-block" TargetMode="External"/>""",
                $"""<a:bodyPr {center} wrap="{wrap}" horzOverflow="clip" lIns="0" rIns="0" tIns="0" bIns="0"/>""");
            if (groupOffset is { } translation)
            {
                const string slidePart = "ppt/slides/slide1.xml";
                XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
                XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
                var slide = XDocument.Parse(parts[slidePart]);
                XElement shape = slide.Descendants(p + "sp").Single();
                XElement transform = shape.Element(p + "spPr")!.Element(a + "xfrm")!;
                XElement offset = transform.Element(a + "off")!;
                XElement extent = transform.Element(a + "ext")!;
                var parentOffset = new XElement(offset);
                offset.SetAttributeValue("x", (int)parentOffset.Attribute("x")! - translation.X);
                offset.SetAttributeValue("y", (int)parentOffset.Attribute("y")! - translation.Y);
                var group = new XElement(p + "grpSp",
                    new XElement(p + "nvGrpSpPr",
                        new XElement(p + "cNvPr", new XAttribute("id", 3), new XAttribute("name", "Centered text group")),
                        new XElement(p + "cNvGrpSpPr"), new XElement(p + "nvPr")),
                    new XElement(p + "grpSpPr", new XElement(a + "xfrm",
                        parentOffset, new XElement(extent),
                        new XElement(a + "chOff", offset.Attributes()), new XElement(a + "chExt", extent.Attributes()))));
                shape.ReplaceWith(group);
                group.Add(shape);
                parts[slidePart] = slide.ToString();
            }

            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(input, default);
            var document = new PptxReader().Read(package, default);
            var resolver = new PortableRenderingTests.PinnedResolver();
            var page = new PptxRenderer(resolver).RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
            return (page, PptxRenderer.InspectTextLayout(document, package, 0, inspectionFonts: new PresentationFontResolver(resolver)));
        }
    }

    public static void PptxVerticalAnchorCenterMovesThePaintedBlockAndItsLink()
    {
        const string shortLabel = "I";
        const string longLabel = "Wwwwwwwwww";
        foreach (var (orientation, direction) in new[] { ("vert", -1d), ("vert270", 1d) })
        {
            PdfPage absent = Render(orientation, "");
            PdfPage disabled = Render(orientation, "anchorCtr='0'");
            PdfPage centered = Render(orientation, "anchorCtr='1'");
            TestAssert.Equal(absent.Content, disabled.Content);
            double? shift = null;
            foreach (string label in new[] { shortLabel, longLabel })
            {
                var before = PortableRenderingTests.ReadPaintedSourceLabel(absent, label);
                var after = PortableRenderingTests.ReadPaintedSourceLabel(centered, label);
                TestAssert.Equal(label.Length, before.Count);
                TestAssert.Equal(label.Length, after.Count);
                shift ??= after[0].Origin.Y - before[0].Origin.Y;
                TestAssert.True(before.Zip(after).All(pair => Math.Abs(pair.Second.Origin.Y - pair.First.Origin.Y - shift.Value) < .002d &&
                    Math.Abs(pair.Second.Origin.X - pair.First.Origin.X) < .002d),
                    "The visible glyphs move together along the writing axis.");
            }
            TestAssert.True(shift.GetValueOrDefault() * direction > 20d, "Both writing directions center the whole block.");
            PdfLinkAnnotation original = absent.Annotations.Single();
            PdfLinkAnnotation moved = centered.Annotations.Single();
            TestAssert.Equal(original.Uri, moved.Uri);
            TestAssert.True(Math.Abs(moved.X - original.X) < .002d &&
                Math.Abs(moved.Y - original.Y - shift.GetValueOrDefault()) < .002d,
                "The run link follows the same translation as its ink.");
        }

        static PdfPage Render(string orientation, string center)
        {
            var parts = RunLinkPackageParts("""
                <a:p><a:r><a:rPr sz="1800"><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>I</a:t></a:r></a:p>
                <a:p><a:r><a:rPr sz="1800"/><a:t>Wwwwwwwwww</a:t></a:r></a:p>
                """,
                """<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/centered-vertical" TargetMode="External"/>""",
                $"""<a:bodyPr vert="{orientation}" {center} lIns="0" rIns="0" tIns="0" bIns="0"/>""");
            const string slidePart = "ppt/slides/slide1.xml";
            XDocument slide = XDocument.Parse(parts[slidePart]);
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XElement bounds = slide.Descendants(a + "ext").Single();
            bounds.SetAttributeValue("cx", 2794000);
            bounds.SetAttributeValue("cy", 2794000);
            parts[slidePart] = slide.ToString();
            using var input = TestFixtures.CreateZipPackage(parts);
            return PptxTests.RenderSingleSlidePage(input, new PortableRenderingTests.PinnedResolver());
        }
    }

    public static void PptxFixedBulletKeepsFirstLineClearOfMarker()
    {
        foreach (var (indent, markerX, firstX) in new[] { (36, 92f, 128f), (0, 92f, 92f), (-20, 72f, 92f) })
        {
            var parts = RunLinkPackageParts($$"""
                <a:p><a:pPr algn="l" marL="254000" indent="{{indent * 12700}}"><a:buChar char="*"/></a:pPr>
                <a:r><a:rPr sz="1800"><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>AaL1</a:t></a:r>
                <a:br/><a:r><a:rPr sz="1800"/><a:t>AaL2</a:t></a:r></a:p>
                """,
                """<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/first-line" TargetMode="External"/>""",
                """<a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/>""");
            PdfPage page = Render(parts);
            var markers = PortableRenderingTests.ReadPaintedSourceLabel(page, "*");
            TestAssert.Equal(1, markers.Count);
            var marker = markers[0];
            var first = PortableRenderingTests.ReadPaintedSourceLabel(page, "AaL1");
            var second = PortableRenderingTests.ReadPaintedSourceLabel(page, "AaL2");
            TestAssert.Equal(4, first.Count);
            TestAssert.Equal(4, second.Count);
            TestAssert.Equal(markerX, marker.Origin.X);
            if (indent != 0)
                TestAssert.Equal(firstX, first[0].Origin.X);
            TestAssert.Equal(92f, second[0].Origin.X);
            TestAssert.Equal(marker.Origin.Y, first[0].Origin.Y);
            if (indent >= 0)
                TestAssert.True(marker.Ink.X + marker.Ink.Width < first[0].Ink.X,
                    "The first line's glyphs clear the marker.");
            TestAssert.True(page.Annotations.Any(link => link.Uri == "https://example.invalid/first-line" &&
                Math.Abs(link.X - first[0].Origin.X) < .002d), "The first-line link follows its text.");
            if (indent < 0) continue;

            const string slidePart = "ppt/slides/slide1.xml";
            string directSlide = parts[slidePart];
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            foreach (var (groupX, groupY) in new[] { (0, 0), (76200, 127000) })
            {
                var document = XDocument.Parse(directSlide);
                XElement shape = document.Descendants(p + "sp").Single();
                XElement transform = shape.Element(p + "spPr")!.Element(a + "xfrm")!;
                XElement offset = transform.Element(a + "off")!;
                XElement extent = transform.Element(a + "ext")!;
                var parentOffset = new XElement(offset);
                offset.SetAttributeValue("x", (int)parentOffset.Attribute("x")! - groupX);
                offset.SetAttributeValue("y", (int)parentOffset.Attribute("y")! - groupY);
                var group = new XElement(p + "grpSp",
                    new XElement(p + "nvGrpSpPr",
                        new XElement(p + "cNvPr", new XAttribute("id", 3), new XAttribute("name", "Bullet group")),
                        new XElement(p + "cNvGrpSpPr"), new XElement(p + "nvPr")),
                    new XElement(p + "grpSpPr", new XElement(a + "xfrm",
                        parentOffset, new XElement(extent),
                        new XElement(a + "chOff", offset.Attributes()), new XElement(a + "chExt", extent.Attributes()))));
                shape.ReplaceWith(group);
                group.Add(shape);
                parts[slidePart] = document.ToString();

                PdfPage grouped = Render(parts);
                TestAssert.Equal(marker, PortableRenderingTests.ReadPaintedSourceLabel(grouped, "*").Single());
                TestAssert.True(first.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(grouped, "AaL1")) &&
                    second.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(grouped, "AaL2")),
                    "A translation-only group preserves the complete first and continuation lines and their painted geometry.");
                TestAssert.True(page.Annotations.SequenceEqual(grouped.Annotations),
                    "The first-line URI and hit box are preserved in page coordinates.");
            }
        }

        static PdfPage Render(Dictionary<string, string> parts)
        {
            using var input = TestFixtures.CreateZipPackage(parts);
            return PptxTests.RenderSingleSlidePage(input, new PortableRenderingTests.PinnedResolver());
        }
    }

    private static PdfPage RenderCroppedRunLink(double left, bool clips, string transformAttributes, bool missing,
        string text = "LONG-LINK", bool clipVertically = false, string? horizontalOverflow = null)
    {
        var parts = RunLinkPackageParts(
            """<a:p><a:r><a:rPr sz="1800"><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>LONG-LINK</a:t></a:r></a:p>""",
            """<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/cropped" TargetMode="External"/>""",
            $"""<a:bodyPr horzOverflow="{horizontalOverflow ?? (clips ? "clip" : "overflow")}" vertOverflow="{(clipVertically ? "clip" : "overflow")}" wrap="none" lIns="0" rIns="0" tIns="0" bIns="0"/>""");
        var xml = XDocument.Parse(parts["ppt/slides/slide1.xml"]);
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var transform = xml.Descendants(a + "xfrm").Single();
        xml.Descendants(a + "t").Single().Value = text;
        transform.Element(a + "off")!.SetAttributeValue("x", (long)(left * 12700d));
        transform.Element(a + "ext")!.SetAttributeValue("cx", 228600);
        if (clipVertically)
        {
            transform.Element(a + "ext")!.SetAttributeValue("cy", 304800);
            xml.Descendants(a + "p").Single().AddAfterSelf(new XElement(a + "p",
                new XElement(a + "r", new XElement(a + "rPr", new XAttribute("sz", "1800")),
                    new XElement(a + "t", "LOWER LINE"))));
        }
        foreach (var attribute in XElement.Parse("<x " + transformAttributes + "/>").Attributes())
            transform.SetAttributeValue(attribute.Name, attribute.Value);
        parts["ppt/slides/slide1.xml"] = xml.ToString();
        using var input = TestFixtures.CreateZipPackage(parts);
        using var package = OoxPackage.Open(input, default);
        var document = new PptxReader().Read(package, default);
        IFontResolver resolver = missing ? new MissingTestFontResolver() : new PortableRenderingTests.PinnedResolver();
        return new PptxRenderer(resolver).RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
    }
}
