using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

using static Lokad.OoxPdf.Tests.PptxInheritanceFixture;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxInheritanceTests
{
    public static void PptxAnchorCenterUsesTheEffectivePlaceholderOwner()
    {
        const string label = "INHERITED";
        string master = PlaceholderShape("1", PlaceholderFrame(40));
        string layout = PlaceholderShape("1", "");
        string slide = PlaceholderShape("1", "", label);
        string centeredMaster = WithAnchorCenter(master, "1");
        string centeredLayout = WithAnchorCenter(layout, "1");

        PdfPage defaultPage = RenderPlaceholderFrames(master, layout, slide);
        PdfPage direct = RenderPlaceholderFrames(master, layout, WithAnchorCenter(slide, "1"));
        PdfPage fromLayout = RenderPlaceholderFrames(master, centeredLayout, slide);
        PdfPage fromMaster = RenderPlaceholderFrames(centeredMaster, layout, slide);
        TestAssert.Equal(direct.Content, fromLayout.Content);
        TestAssert.Equal(direct.Content, fromMaster.Content);
        TestAssert.Equal(defaultPage.Content, RenderPlaceholderFrames(centeredMaster, centeredLayout, WithAnchorCenter(slide, "0")).Content);
        TestAssert.Equal(defaultPage.Content, RenderPlaceholderFrames(centeredMaster, WithAnchorCenter(layout, "0"), slide).Content);

        var ordinary = PortableRenderingTests.ReadPaintedSourceLabel(defaultPage, label);
        var centered = PortableRenderingTests.ReadPaintedSourceLabel(direct, label);
        TestAssert.Equal(label.Length, centered.Count);
        TestAssert.Equal(label.Length, ordinary.Count);
        TestAssert.True(centered[0].Origin.X - ordinary[0].Origin.X > 40d, "The effective flag centers the visible label in its inherited frame.");
        TestAssert.Equal(ordinary[0].Origin.Y, centered[0].Origin.Y);

        foreach (string axis in new[] { "vert='vert270'", "rot='5400000'" })
        {
            string transformed = BodyProperty(slide, axis);
            TestAssert.Equal(RenderPlaceholderFrames(master, layout, transformed).Content,
                RenderPlaceholderFrames(centeredMaster, layout, transformed).Content);
        }
        TestAssert.Equal(RenderPlaceholderFrames(master, layout, slide, grouped: true).Content,
            RenderPlaceholderFrames(centeredMaster, layout, slide, grouped: true).Content);

        static string WithAnchorCenter(string shape, string value) => BodyProperty(shape, $"anchorCtr='{value}'");
        static string BodyProperty(string shape, string attribute) =>
            shape.Replace("<a:bodyPr ", $"<a:bodyPr {attribute} ", StringComparison.Ordinal);
    }

    public static void PptxUprightBodyTextKeepsItsPaintAngleAcrossPlaceholderOwners()
    {
        const string label = "UPRIGHT";
        const string rotation = "rot='5400000'";
        string frame = PlaceholderFrame(160, width: 120, height: 100);
        string layout = PlaceholderShape("1", frame);
        string slide = PlaceholderShape("1", frame, label, link: true, fill: "FF0000");
        string uprightLayout = AddBodyProperties(layout, "upright='true'");

        PdfPage control = RenderPlaceholderFrames("", layout, slide);
        PdfPage rotated = RenderPlaceholderFrames("", layout, AddBodyProperties(slide, rotation));
        PdfPage direct = RenderPlaceholderFrames("", layout, AddBodyProperties(slide, rotation + " upright='1'"));
        PdfPage inherited = RenderPlaceholderFrames("", uprightLayout, AddBodyProperties(slide, rotation));
        PdfPage explicitFalse = RenderPlaceholderFrames("", uprightLayout, AddBodyProperties(slide, rotation + " upright='0'"));
        foreach (PdfPage page in new[] { direct, inherited, explicitFalse })
        {
            TestAssert.Equal(rotated.Content, page.Content);
            TestAssert.Equal(rotated.Annotations.Single(), page.Annotations.Single());
        }

        string rotatedFrame = frame.Replace("<a:xfrm>", "<a:xfrm " + rotation + ">", StringComparison.Ordinal);
        string rotatedShape = PlaceholderShape("1", rotatedFrame, label, fill: "FF0000");
        PdfPage shapeOnly = RenderPlaceholderFrames("", layout, rotatedShape);
        PdfPage uprightShape = RenderPlaceholderFrames("", uprightLayout, rotatedShape);
        var straightInk = PortableRenderingTests.ReadPaintedSourceLabel(control, label);
        var uprightInk = PortableRenderingTests.ReadPaintedSourceLabel(uprightShape, label);
        var shapeInk = PortableRenderingTests.ReadPaintedSourceLabel(shapeOnly, label);
        var bodyInk = PortableRenderingTests.ReadPaintedSourceLabel(rotated, label);
        TestAssert.Equal(label.Length, straightInk.Count);
        TestAssert.Equal(label.Length, shapeInk.Count);
        TestAssert.Equal(label.Length, bodyInk.Count);
        TestAssert.True(straightInk.SequenceEqual(uprightInk), "An upright shape keeps the unrotated glyph positions.");
        TestAssert.True(Math.Abs(shapeInk[^1].Origin.X - shapeInk[0].Origin.X) < .001 &&
            Math.Abs(shapeInk[^1].Origin.Y - shapeInk[0].Origin.Y) > 10 &&
            shapeInk.Select(glyph => glyph.Origin).SequenceEqual(bodyInk.Select(glyph => glyph.Origin)),
            "Without upright compensation, the two distinct rotation owners produce the same glyph angle.");

        static string AddBodyProperties(string shape, string attributes) =>
            shape.Replace("<a:bodyPr ", "<a:bodyPr " + attributes + " ", StringComparison.Ordinal);
    }

    public static void PptxParagraphAlignmentAcceptsXmlWhitespaceAcrossStyleOwners()
    {
        const string label = "Heading";
        const string paddedCenter = " &#x9;ctr&#xD;&#xA; ";
        string frame = PlaceholderFrame(-30, width: 200);
        string layout = PlaceholderShape("1", frame);
        string slide = PlaceholderShape("1", frame, label);

        PdfPage center = RenderParagraphAlignment("ctr");
        PdfPage left = RenderParagraphAlignment("l");
        string inheritedCenter = layout.Replace("<a:lvl1pPr>",
            $"<a:lvl1pPr algn='{paddedCenter}'>", StringComparison.Ordinal);
        TestAssert.Equal(label.Length, PortableRenderingTests.ReadPaintedSourceLabel(center, label).Count);
        TestAssert.True(center.Content != left.Content, "The centered and left-aligned controls should paint at different positions.");
        TestAssert.Equal(center.Content, RenderParagraphAlignment(paddedCenter).Content);
        TestAssert.Equal(center.Content, RenderPlaceholderFrames("", inheritedCenter, slide).Content);
        TestAssert.Equal(left.Content, RenderParagraphAlignment("c tr").Content);
        TestAssert.Equal(left.Content, RenderParagraphAlignment("&#xA0;ctr").Content);

        PdfPage RenderParagraphAlignment(string value) => RenderPlaceholderFrames("", layout,
            slide.Replace("<a:p>", $"<a:p><a:pPr algn='{value}'/>", StringComparison.Ordinal));
    }

    public static void PptxPlaceholderFramesKeepInkAndLinksAcrossEmptyOwners()
    {
        foreach (bool grouped in new[] { false, true })
        foreach (int frameOwner in new[] { 0, 1, 2 })
        {
            int x = 40 + frameOwner * 40;
            string frame = PlaceholderFrame(x);
            PdfPage control = RenderPlaceholderFrames(
                PlaceholderShape("1", PlaceholderFrame(40)), PlaceholderShape("1", PlaceholderFrame(80)),
                PlaceholderShape("1", frame, "INHERITED", link: true), grouped);
            string?[] emptyOwners = frameOwner == 2 ? [""]
                : [null, "", "<a:xfrm><a:off x=\"0\" y=\"0\"/></a:xfrm>"];
            foreach (string? empty in emptyOwners)
            {
                PdfPage page = RenderPlaceholderFrames(
                    PlaceholderShape("1", PlaceholderFrame(40)),
                    PlaceholderShape("1", frameOwner == 0 ? empty : PlaceholderFrame(80)),
                    PlaceholderShape("1", frameOwner == 2 ? frame : empty, "INHERITED", link: true), grouped);
                TestAssert.Equal("INHERITED".Length, PortableRenderingTests.ReadPaintedSourceLabel(page, "INHERITED").Count);
                TestAssert.Equal(control.Content, page.Content);
                var annotation = page.Annotations.Single();
                TestAssert.Equal((double)x + (grouped ? 100 : 0), annotation.X);
                TestAssert.Equal(grouped ? 320d : 420d, annotation.Y);
                TestAssert.Equal(300d, annotation.Width);
                TestAssert.Equal(80d, annotation.Height);
                TestAssert.Equal("https://example.test/placeholder", annotation.Uri);
                PdfContentValidator.ValidatePage(page, 0, default);
            }
        }

        // A truly absent frame still cannot be placed. A complete zero-size
        // declaration stays an explicit frame rather than falling through.
        WithDeck(PlaceholderFrameParts(PlaceholderShape("1", ""), PlaceholderShape("1", ""),
            PlaceholderShape("1", "", "INHERITED")), (document, package) =>
                TestAssert.Equal(0, PptxRenderer.InspectTextFrameModels(document, package, 0).Count));
        WithDeck(PlaceholderFrameParts(PlaceholderShape("1", PlaceholderFrame(40)), PlaceholderShape("1", ""),
            PlaceholderShape("1", PlaceholderFrame(120, 0, 0), "INHERITED")), (document, package) =>
            {
                var frame = PptxRenderer.InspectTextFrameModels(document, package, 0).Single();
                TestAssert.Equal(120d, frame.FrameX);
                TestAssert.Equal(0d, frame.FrameWidth);
                TestAssert.Equal(0d, frame.FrameHeight);
                TestAssert.True(!frame.UsesInheritedShapeBounds, "A complete direct zero-size frame retains its owner.");
            });

        string master = PlaceholderShape("1", PlaceholderFrame(40));
        string slide = PlaceholderShape("1", "", "INHERITED", link: true);
        string layoutExtension = "<p:extLst><p:ext uri='{5D154C70-1063-4818-8DFE-C915C125A6AD}'>" +
            "<case:payload xmlns:case='urn:ooxpdf:test'>" + PlaceholderShape("1", PlaceholderFrame(270)) +
            "</case:payload></p:ext></p:extLst>";
        PdfPage noLayoutMatch = RenderPlaceholderFrames(master, "", slide);
        PdfPage extension = RenderPlaceholderFrames(master, layoutExtension, slide);
        TestAssert.Equal(noLayoutMatch.Content, extension.Content);
        TestAssert.Equal(noLayoutMatch.Annotations.Single(), extension.Annotations.Single());
        TestAssert.Equal(40d, extension.Annotations.Single().X);
    }

    public static void PptxPlaceholderIndicesKeepNumericOwnersAndExplicitFallbacks()
    {
        foreach (string index in new[] { "2", "4000000000" })
        {
            string peers = PlaceholderShape("1", PlaceholderFrame(40, 12, 6), color: "0000FF") +
                PlaceholderShape(index, PlaceholderFrame(40), id: 3, color: "FF0000");
            PdfPage RenderIndex(string? lexical) => RenderPlaceholderFrames("", peers,
                PlaceholderShape(lexical, "", "CROSSING"));
            PdfPage canonical = RenderIndex(index);
            TestAssert.Equal(8, PortableRenderingTests.ReadPaintedSourceLabel(canonical, "CROSSING").Count);
            TestAssert.Contains("1 0 0 rg", canonical.Content);
            foreach (string lexical in new[] { "0" + index, "  " + index + "  ", "0000" + index, "+" + index })
            {
                PdfPage page = RenderIndex(lexical);
                TestAssert.Equal(canonical.Content, page.Content);
                var ink = PortableRenderingTests.ReadPaintedSourceLabel(page, "CROSSING");
                TestAssert.Equal(8, ink.Count);
                TestAssert.True(ink.All(glyph => Math.Abs(glyph.Origin.Y - ink[0].Origin.Y) < .001),
                    "Equivalent numeric IDs retain the wide peer and one line of actual ink.");
            }
            PdfPage fallback = RenderIndex("1");
            TestAssert.True(fallback.Content != canonical.Content, "Distinct peer IDs retain independent frames and styles.");
            TestAssert.Contains("0 0 1 rg", fallback.Content);
            foreach (string? lexical in new string?[] { null, "3", "bad", "-2", "4294967296" })
                TestAssert.Equal(fallback.Content, RenderIndex(lexical).Content);
        }

        // Malformed exact-spelling recovery is independent of numeric matching.
        string malformedPeers = PlaceholderShape("1", PlaceholderFrame(80)) + PlaceholderShape("bad", PlaceholderFrame(40), id: 3);
        TestAssert.Equal(RenderPlaceholderFrames("", malformedPeers, PlaceholderShape("bad", "", "CROSSING")).Content,
            RenderPlaceholderFrames("", malformedPeers, PlaceholderShape("bad", PlaceholderFrame(40), "CROSSING")).Content);
    }

    public static void PptxIndexedPlaceholderInheritsTheMatchedTextStyleType()
    {
        string master = PlaceholderShape("1", PlaceholderFrame(40));
        string layout = PlaceholderShape("1", "").Replace(" type='body'", "", StringComparison.Ordinal);
        PdfPage typed = Render("1", " type='body'");
        PdfPage untyped = Render("0001", "");
        var ink = PortableRenderingTests.ReadPaintedSourceLabel(untyped, "AB");
        TestAssert.Equal(2, ink.Count);
        TestAssert.Equal(typed.Content, untyped.Content);
        TestAssert.Equal(typed.Annotations.Single(), untyped.Annotations.Single());
        TestAssert.Equal(115d, ink[0].Origin.X);
        TestAssert.Equal(223d, ink[1].Origin.X);

        PdfPage other = Render("1", " type='obj'");
        TestAssert.Equal(40d, PortableRenderingTests.ReadPaintedSourceLabel(other, "AB")[0].Origin.X);
        TestAssert.Equal(other.Content, Render("3", "").Content);
        TestAssert.Equal(other.Content, Render("bad", "").Content);

        PdfPage Render(string index, string type)
        {
            string slide = PlaceholderShape(index, PlaceholderFrame(40), "A&#x9;B", link: true)
                .Replace(" type='body'", type, StringComparison.Ordinal);
            var parts = PlaceholderFrameParts(master, layout, slide);
            Edit(parts, "ppt/slideMasters/slideMaster1.xml", xml => xml.Root!.Add(
                new XElement(P + "txStyles",
                    new XElement(P + "bodyStyle", new XElement(A + "lvl1pPr", new XAttribute("marL", "952500"),
                        new XElement(A + "tabLst", new XElement(A + "tab", new XAttribute("pos", "1371600"))))),
                    new XElement(P + "otherStyle", new XElement(A + "lvl1pPr")))));
            PdfPage? output = null;
            WithDeck(parts, (document, package) => output = PptxInheritanceTests.Render(document, package).Single());
            return output ?? throw new InvalidOperationException("The placeholder did not produce a page.");
        }
    }

    public static void PptxOrdinarySlideTextBoxUsesPresentationTabDefaults()
    {
        TestAssert.Equal(112d, SecondGlyphX(textBox: true));
        TestAssert.Equal(88d, SecondGlyphX(textBox: false));
        TestAssert.Equal(76d, SecondGlyphX(textBox: true, presentationTab: "457200"));
        TestAssert.Equal(64d, SecondGlyphX(textBox: true, presentationTab: "457200", directTab: "304800"));

        static double SecondGlyphX(bool textBox, string? presentationTab = null, string? directTab = null)
        {
            string slide = PlaceholderShape(null, PlaceholderFrame(40), "A&#x9;B")
                .Replace("<p:ph type='body'/>", "", StringComparison.Ordinal);
            if (textBox) slide = slide.Replace("<p:cNvSpPr/>", "<p:cNvSpPr txBox='1'/>", StringComparison.Ordinal);
            if (directTab is not null)
                slide = slide.Replace("<a:p>", $"<a:p><a:pPr defTabSz='{directTab}'/>", StringComparison.Ordinal);
            var parts = PlaceholderFrameParts("", "", slide);
            Edit(parts, "ppt/slideMasters/slideMaster1.xml", xml => xml.Root!.Add(
                new XElement(P + "txStyles", new XElement(P + "otherStyle",
                    new XElement(A + "lvl1pPr", new XAttribute("defTabSz", "609600"))))));
            if (presentationTab is not null)
                Edit(parts, "ppt/presentation.xml", xml => xml.Root!.Add(new XElement(P + "defaultTextStyle",
                    new XElement(A + "lvl1pPr", new XAttribute("defTabSz", presentationTab)))));
            double result = 0d;
            WithDeck(parts, (document, package) => result = PortableRenderingTests.ReadPaintedSourceLabel(
                Render(document, package).Single(), "AB")[1].Origin.X);
            return result;
        }
    }

    public static void PptxPlaceholderLocalPaintUsesItsResolvedFrame()
    {
        string master = PlaceholderShape("1", PlaceholderFrame(40), fill: "FF0000");
        foreach (bool layoutHasFrame in new[] { true, false })
        {
            string layout = PlaceholderShape("1", layoutHasFrame ? PlaceholderFrame(80) : "", fill: "0000FF");
            int inheritedX = layoutHasFrame ? 80 : 40;
            PdfPage inherited = RenderPlaceholderFrames(master, layout, PaintedSlide(""));
            PdfPage materialized = RenderPlaceholderFrames(master, layout, PaintedSlide(PlaceholderFrame(inheritedX)));
            AssertPaint(inherited, inheritedX);
            TestAssert.Equal(materialized.Content, inherited.Content);
            TestAssert.Equal(materialized.Annotations.Single(), inherited.Annotations.Single());
            foreach (string local in new[] { "<a:xfrm/>", "<a:xfrm flipH='0'/>", "<a:xfrm rot='+0' flipV='false'/>" })
            {
                PdfPage equivalent = RenderPlaceholderFrames(master, layout, PaintedSlide(local));
                TestAssert.Equal(inherited.Content, equivalent.Content);
                TestAssert.Equal(inherited.Annotations.Single(), equivalent.Annotations.Single());
            }
            AssertPaint(RenderPlaceholderFrames(master, layout, PaintedSlide(PlaceholderFrame(120))), 120);
        }

        foreach (string local in new[] { "<a:xfrm><a:off x='0' y='0'/></a:xfrm>", "<a:xfrm flipH='1'/>", "<a:xfrm rot='5400000'/>" })
        {
            PdfPage unresolved = RenderPlaceholderFrames(master, "", PaintedSlide(local));
            TestAssert.DoesNotContain("0 1 0 rg", unresolved.Content);
            TestAssert.Equal("INHERITED".Length, PortableRenderingTests.ReadPaintedSourceLabel(unresolved, "INHERITED").Count);
        }

        string reflectedLayout = PlaceholderShape("1", PlaceholderFrame(80).Replace("<a:xfrm>", "<a:xfrm flipV='1'>", StringComparison.Ordinal));
        PdfPage reflected = RenderPlaceholderFrames(master, reflectedLayout, PaintedSlide(""));
        TestAssert.Contains("0 1 0 rg", reflected.Content);
        PdfPage sameReflection = RenderPlaceholderFrames(master, reflectedLayout, PaintedSlide("<a:xfrm flipH='false'/>"));
        TestAssert.Equal(reflected.Content, sameReflection.Content);
        TestAssert.Equal(reflected.Annotations.Single(), sameReflection.Annotations.Single());

        PdfPage conflicting = RenderPlaceholderFrames(master, reflectedLayout, PaintedSlide("<a:xfrm flipV='0'/>"));
        TestAssert.DoesNotContain("0 1 0 rg", conflicting.Content);
        TestAssert.Equal(reflected.Annotations.Single(), conflicting.Annotations.Single());

        static string PaintedSlide(string frame) => PlaceholderShape("1", frame, "INHERITED", link: true, fill: "00FF00");

        static void AssertPaint(PdfPage page, int x)
        {
            TestAssert.Contains($"0 1 0 rg\n{x} 420 300 80 re f*", page.Content.ReplaceLineEndings("\n"));
            TestAssert.DoesNotContain("1 0 0 rg", page.Content);
            TestAssert.DoesNotContain("0 0 1 rg", page.Content);
            TestAssert.Equal("INHERITED".Length, PortableRenderingTests.ReadPaintedSourceLabel(page, "INHERITED").Count);
            var link = page.Annotations.Single();
            TestAssert.Equal((double)x, link.X);
            TestAssert.Equal(420d, link.Y);
            TestAssert.Equal(300d, link.Width);
            TestAssert.Equal(80d, link.Height);
            TestAssert.Equal("https://example.test/placeholder", link.Uri);
        }
    }

    private static PdfPage RenderPlaceholderFrames(string master, string layout, string slide, bool grouped = false)
    {
        PdfPage? page = null;
        WithDeck(PlaceholderFrameParts(master, layout, slide, grouped), (document, package) => page = Render(document, package).Single());
        return page ?? throw new InvalidOperationException("The placeholder control produced no page.");
    }

    private static Dictionary<string, byte[]> PlaceholderFrameParts(string master, string layout, string slide, bool grouped = false)
    {
        string Story(string kind, string shapes) => $"<p:{kind} xmlns:p='{P}' xmlns:a='{A}' xmlns:r='{R}'><p:cSld><p:spTree>{shapes}</p:spTree></p:cSld></p:{kind}>";
        if (grouped)
            slide = "<p:grpSp><p:nvGrpSpPr><p:cNvPr id='10' name='Group'/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>" +
                "<p:grpSpPr><a:xfrm><a:off x='1270000' y='1270000'/><a:ext cx='9144000' cy='6858000'/>" +
                "<a:chOff x='0' y='0'/><a:chExt cx='9144000' cy='6858000'/></a:xfrm></p:grpSpPr>" + slide + "</p:grpSp>";
        return new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8(PptxTests.BasicContentTypes().Replace("</Types>",
                "<Override PartName='/ppt/slideLayouts/slideLayout1.xml' ContentType='application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml'/>" +
                "<Override PartName='/ppt/slideMasters/slideMaster1.xml' ContentType='application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml'/></Types>", StringComparison.Ordinal)),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8(Story("sld", slide)),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8(Relationships(
                "<Relationship Id='layout' Type='" + R + "/slideLayout' Target='../slideLayouts/slideLayout1.xml'/>" +
                "<Relationship Id='link' Type='" + R + "/hyperlink' Target='https://example.test/placeholder' TargetMode='External'/>")),
            ["ppt/slideLayouts/slideLayout1.xml"] = TestFixtures.Utf8(Story("sldLayout", layout)),
            ["ppt/slideLayouts/_rels/slideLayout1.xml.rels"] = TestFixtures.Utf8(Relationships(
                "<Relationship Id='master' Type='" + R + "/slideMaster' Target='../slideMasters/slideMaster1.xml'/>")),
            ["ppt/slideMasters/slideMaster1.xml"] = TestFixtures.Utf8(Story("sldMaster", master)),
        };

        static string Relationships(string entries) => "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>" + entries + "</Relationships>";
    }

    private static string PlaceholderFrame(int x, int width = 300, int height = 80) =>
        $"<a:xfrm><a:off x='{x * 12700}' y='508000'/><a:ext cx='{width * 12700}' cy='{height * 12700}'/></a:xfrm>";

    private static string PlaceholderShape(string? index, string? frame, string text = "", int id = 2, bool link = false,
        string color = "000000", string? fill = null)
    {
        string phIndex = index is null ? "" : " idx='" + index + "'";
        string fillPaint = fill is null ? "<a:noFill/>" : $"<a:solidFill><a:srgbClr val='{fill}'/></a:solidFill>";
        string properties = frame is null ? "" : "<p:spPr>" + frame + "<a:prstGeom prst='rect'/>" + fillPaint + "<a:ln><a:noFill/></a:ln></p:spPr>";
        string click = link ? "<a:hlinkClick r:id='link'/>" : "";
        // The empty inherited paragraph owns defaults; the actual source run
        // does not repeat them, so matching affects typography as well as width.
        string listStyle = text.Length == 0 ? "<a:lvl1pPr><a:defRPr sz='1800'><a:solidFill><a:srgbClr val='" + color +
            "'/></a:solidFill><a:latin typeface='DejaVu Sans'/></a:defRPr></a:lvl1pPr>" : "";
        return $"<p:sp><p:nvSpPr><p:cNvPr id='{id}' name='Placeholder'>{click}</p:cNvPr><p:cNvSpPr/><p:nvPr><p:ph type='body'{phIndex}/></p:nvPr></p:nvSpPr>" +
            properties + "<p:txBody><a:bodyPr lIns='0' rIns='0' tIns='0' bIns='0'/><a:lstStyle>" + listStyle +
            "</a:lstStyle><a:p><a:r><a:t>" + text + "</a:t></a:r></a:p></p:txBody></p:sp>";
    }
}
