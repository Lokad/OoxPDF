using System.Globalization;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static class PptxAffineGeometryTests
{
    public static void PptxNodeHyperlinkBoundsFollowLeafPaintTransforms()
    {
        foreach (var sample in new[] {
            (Angle: 0, Flip: false, Expected: new PdfRectangle(90, 425, 120, 30)),
            (Angle: 90, Flip: false, Expected: new PdfRectangle(135, 380, 30, 120)),
            (Angle: 45, Flip: true, Expected: new PdfRectangle(96.966991411, 386.966991411, 106.066017178, 106.066017178))
        })
        {
            var annotation = RenderAffineLinkPage(sample.Angle, sample.Flip, grouped: false).Annotations.Single();
            AssertFrame(sample.Expected, annotation);
        }
    }

    public static void PptxNodeHyperlinkBoundsComposeGroupScaleAndLeafRotation()
    {
        // The group doubles slide X and translates by (36,54)pt. The off-center
        // 120x30pt leaf keeps its mapped center (336,386 in PDF), and doubles
        // its local height because its local Y axis now follows slide X.
        string sibling = AffineLinkRectangle(0, false, 140, 220, 120, 30,
            id: 4, color: "00FF00", linked: false);
        string flatSibling = AffineLinkRectangle(0, false, 316, 274, 240, 30,
            id: 4, color: "00FF00", linked: false);
        foreach (int angle in new[] { 90, 270 })
        {
            string leaf = AffineLinkRectangle(angle, false, 90, 85, 120, 30, body: """
                <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:endParaRPr lang="en-US"/></a:p></p:txBody>
                """);
            PdfPage grouped = RenderLinkPage(ScaleAffineLinkChildren(leaf + sibling));
            PdfPage flat = RenderLinkPage(AffineLinkRectangle(angle, false, 276, 124, 120, 60) + flatSibling);
            TestAssert.Contains("1 0 0 rg", flat.Content);
            TestAssert.Contains("0 1 0 rg", flat.Content);
            TestAssert.Equal(flat.Content, grouped.Content);
            AssertFrame(new PdfRectangle(306, 326, 60, 120), grouped.Annotations.Single());
            AssertFrame(new PdfRectangle(306, 326, 60, 120), flat.Annotations.Single());
        }

        // A turned parent maps the leaf center around its own center, after
        // applying the group scales in slide axes. The local size still swaps.
        PdfPage turnedGroup = RenderLinkPage(ScaleAffineLinkChildren(
            AffineLinkRectangle(90, false, 90, 85, 120, 30), angle: 90));
        PdfPage flatTurned = RenderLinkPage(AffineLinkRectangle(180, false, 266, 234, 120, 60));
        TestAssert.Equal(flatTurned.Content, turnedGroup.Content);
        AssertFrame(new PdfRectangle(266, 246, 120, 60), turnedGroup.Annotations.Single());

        // Real text retains its existing shared frame with the vector.
        string labeled = AffineLinkRectangle(90, false, 90, 85, 120, 30, body: """
            <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Caption</a:t></a:r></a:p></p:txBody>
            """);
        PdfPage labeledGroup = RenderLinkPage(ScaleAffineLinkChildren(labeled));
        AssertFrame(new PdfRectangle(321, 266, 30, 240), labeledGroup.Annotations.Single());
        TestAssert.True(labeledGroup.Content.Contains(" TJ", StringComparison.Ordinal) ||
            labeledGroup.Content.Contains("> Tj", StringComparison.Ordinal), "Expected the grouped caption to paint.");
        string plainLeaf = AffineLinkRectangle(90, false, 90, 85, 120, 30);
        string zoomed = ScaleAffineLinkChildren(plainLeaf + sibling,
            id: 5, offsetX: 0, offsetY: 0, outputHeight: 600);
        foreach (int turn in new[] { 0, 90 })
        {
            PdfPage direct = RenderLinkPage(ScaleAffineLinkChildren(plainLeaf + sibling, angle: turn));
            foreach (int wrapperTurn in new[] { 0, 360, -360 })
            {
                string wrapped = ScaleAffineLinkChildren(plainLeaf + sibling, id: 5, offsetX: 0, offsetY: 0,
                    outputWidth: 240, angle: wrapperTurn);
                PdfPage nested = RenderLinkPage(ScaleAffineLinkChildren(wrapped, angle: turn));
                TestAssert.Equal(direct.Content, nested.Content);
                TestAssert.Equal(direct.Annotations.Single(), nested.Annotations.Single());
            }

            const int childX = -48, childY = 20;
            string rebasedLeaf = AffineLinkRectangle(90, false, 90 + childX, 85 + childY, 120, 30);
            string rebasedSibling = AffineLinkRectangle(0, false, 140 + childX, 220 + childY, 120, 30,
                id: 4, color: "00FF00", linked: false);
            string rebased = ScaleAffineLinkChildren(rebasedLeaf + rebasedSibling, id: 5, offsetX: 0, offsetY: 0,
                outputWidth: 240, childX: childX, childY: childY);
            PdfPage nestedRebased = RenderLinkPage(ScaleAffineLinkChildren(rebased, angle: turn));
            TestAssert.Equal(direct.Content, nestedRebased.Content);
            TestAssert.Equal(direct.Annotations.Single(), nestedRebased.Annotations.Single());

            // A uniform inner 2x and halved outer scales reproduce the direct mapping.
            PdfPage factored = RenderLinkPage(ScaleAffineLinkChildren(zoomed,
                inputWidth: 480, inputHeight: 600, angle: turn));
            TestAssert.Equal(direct.Content, factored.Content);
            TestAssert.Equal(direct.Annotations.Single(), factored.Annotations.Single());
        }

        string scaled = ScaleAffineLinkChildren(plainLeaf, id: 5, offsetX: 0, offsetY: 0);
        PdfPage compound = RenderLinkPage(ScaleAffineLinkChildren(scaled));
        PdfPage flatCompound = RenderLinkPage(AffineLinkRectangle(90, false, 396, 139, 480, 30));
        TestAssert.Equal(flatCompound.Content, compound.Content);
        AssertFrame(new PdfRectangle(621, 146, 30, 394), compound.Annotations.Single());
    }

    public static void PptxHalfTurnGroupWrapperPreservesLeafPaintAndLink()
    {
        const int frameWidth = 240;
        const int frameHeight = 300;
        string leaf = AffineLinkRectangle(90, false, 90, 85, 120, 30);
        string sibling = AffineLinkRectangle(0, false, 60, 220, 80, 30,
            id: 4, color: "00FF00", linked: false);

        // Reflect the authored leaf boxes and add a local half-turn. The inner
        // group reverses that edit in the same child frame, before outer scaling.
        string reversedLeaf = AffineLinkRectangle(270, false, frameWidth - 90 - 120, frameHeight - 85 - 30, 120, 30);
        string reversedSibling = AffineLinkRectangle(180, false, frameWidth - 60 - 80, frameHeight - 220 - 30, 80, 30,
            id: 4, color: "00FF00", linked: false);

        foreach (int outerTurn in new[] { 0, 90 })
        {
            PdfPage direct = RenderLinkPage(ScaleAffineLinkChildren(leaf + sibling, angle: outerTurn));
            TestAssert.Contains("1 0 0 rg", direct.Content);
            TestAssert.Contains("0 1 0 rg", direct.Content);
            if (outerTurn == 0)
                AssertFrame(new PdfRectangle(306, 326, 60, 120), direct.Annotations.Single());

            foreach (int halfTurn in new[] { 180, -180, 540, -540 })
            {
                string wrapper = ScaleAffineLinkChildren(reversedLeaf + reversedSibling, id: 5,
                    offsetX: 0, offsetY: 0, outputWidth: frameWidth, angle: halfTurn);
                PdfPage nested = RenderLinkPage(ScaleAffineLinkChildren(wrapper, angle: outerTurn));
                TestAssert.Equal(direct.Content, nested.Content);
                TestAssert.Equal(direct.Annotations.Single(), nested.Annotations.Single());
            }

            const int childX = 12, childY = -17;
            string rebasedLeaf = AffineLinkRectangle(270, false, frameWidth - 90 - 120 + childX,
                frameHeight - 85 - 30 + childY, 120, 30);
            string rebasedSibling = AffineLinkRectangle(180, false, frameWidth - 60 - 80 + childX,
                frameHeight - 220 - 30 + childY, 80, 30, id: 4, color: "00FF00", linked: false);
            string rebased = ScaleAffineLinkChildren(rebasedLeaf + rebasedSibling, id: 5, offsetX: 0, offsetY: 0,
                outputWidth: frameWidth, angle: 180, childX: childX, childY: childY);
            PdfPage nestedRebased = RenderLinkPage(ScaleAffineLinkChildren(rebased, angle: outerTurn));
            TestAssert.Equal(direct.Content, nestedRebased.Content);
            TestAssert.Equal(direct.Annotations.Single(), nestedRebased.Annotations.Single());
        }

        // A quarter-turn of the same inner frame retains the legacy mapped
        // geometry until its separate leaf-axis rule is established.
        string quarterWrapper = ScaleAffineLinkChildren(leaf, id: 5, offsetX: 0, offsetY: 0,
            outputWidth: frameWidth, angle: 90);
        PdfPage quarter = RenderLinkPage(ScaleAffineLinkChildren(quarterWrapper));
        PdfPage existingQuarter = RenderLinkPage(AffineLinkRectangle(180, false, 206, 249, 240, 30));
        TestAssert.Equal(existingQuarter.Content, quarter.Content);
        TestAssert.Equal(existingQuarter.Annotations.Single(), quarter.Annotations.Single());
    }

    public static void PptxGroupChildFrameDefaultsKeepPaintAndLink()
    {
        string leaf = AffineLinkRectangle(0, false, 150, 120, 80, 40);
        PdfPage zeroWidth = RenderLinkPage(ScaleAffineLinkChildren(leaf, inputWidth: 0, inputHeight: 200,
            offsetX: 100, offsetY: 100, outputWidth: 400, outputHeight: 200, childX: 100, childY: 100));
        CheckFrame(zeroWidth, 150, 120, 80, 40);

        PdfPage zeroWidthScaledHeight = RenderLinkPage(ScaleAffineLinkChildren(leaf, inputWidth: 0, inputHeight: 200,
            offsetX: 100, offsetY: 100, outputWidth: 400, outputHeight: 400, childX: 100, childY: 100));
        CheckFrame(zeroWidthScaledHeight, 150, 140, 80, 80);

        PdfPage zeroHeightScaledWidth = RenderLinkPage(ScaleAffineLinkChildren(leaf, inputWidth: 200, inputHeight: 0,
            offsetX: 100, offsetY: 100, outputWidth: 400, outputHeight: 200, childX: 100, childY: 100));
        CheckFrame(zeroHeightScaledWidth, 200, 120, 160, 40);

        PdfPage omittedChildFrame = RenderLinkPage(ScaleAffineLinkChildren(leaf,
            offsetX: 100, offsetY: 100, outputWidth: 400, outputHeight: 200, hasChildFrame: false));
        CheckFrame(omittedChildFrame, 250, 220, 80, 40);

        static void CheckFrame(PdfPage page, int x, int top, int width, int height)
        {
            PdfPage flat = RenderLinkPage(AffineLinkRectangle(0, false, x, top, width, height));
            TestAssert.Contains("1 0 0 rg", flat.Content);
            TestAssert.Equal(flat.Content, page.Content);
            AssertFrame(new PdfRectangle(x, 540 - top - height, width, height), page.Annotations.Single());
        }
    }

    public static void PptxDirectGroupShapePaintAndLinkFollowAngleBandBoundaries()
    {
        foreach (var (angle, swap) in new (double, bool)[]
        {
            (44.999, false), (45, true), (134.999, true), (135, false),
            (224.999, false), (225, true), (314.999, true), (315, false)
        })
        {
            PdfPage grouped = RenderLinkPage(ScaleAffineLinkChildren(AffineLinkRectangle(angle, false, 90, 85, 120, 30)));
            PdfPage flat = RenderLinkPage(swap
                ? AffineLinkRectangle(angle, false, 276, 124, 120, 60)
                : AffineLinkRectangle(angle, false, 216, 139, 240, 30));

            // The authored group changes size in the leaf's own axes without moving the mapped center.
            double radians = angle * Math.PI / 180d;
            double width = (swap ? 120 : 240) * Math.Abs(Math.Cos(radians)) + (swap ? 60 : 30) * Math.Abs(Math.Sin(radians));
            double height = (swap ? 120 : 240) * Math.Abs(Math.Sin(radians)) + (swap ? 60 : 30) * Math.Abs(Math.Cos(radians));
            TestAssert.Contains("1 0 0 rg", flat.Content);
            TestAssert.Equal(flat.Content, grouped.Content);
            AssertFrame(new PdfRectangle(336 - width / 2d, 386 - height / 2d, width, height), grouped.Annotations.Single());
        }
    }

    public static void PptxReflectedGroupPaintMatchesFlattenedTriangle()
    {
        // The 90-degree outer turn takes the reflected leaf center around (216,174).
        // An odd number of reflected axes reverses the 90-degree leaf turn.
        foreach (var sample in new[] {
            (FlipH: 1, FlipV: 0, X: 176, Y: 189, Angle: 0),
            (FlipH: 0, FlipV: 1, X: 136, Y: 129, Angle: 0),
            (FlipH: 0, FlipV: 0, X: 176, Y: 129, Angle: 180),
            (FlipH: 1, FlipV: 1, X: 136, Y: 189, Angle: 180)
        })
        {
            string child = Triangle(90, 85, 90);
            string grouped = Group(3, 36, 54, 360, 240, 90, sample.FlipH, sample.FlipV, child);
            string flat = Triangle(sample.X, sample.Y, sample.Angle, sample.FlipH, sample.FlipV);
            AssertSameTriangle(flat, grouped);
        }

        // Inner vertical reflection and turn place the leaf center at (155,95)
        // in the outer group. The outer horizontal reflection places it at (241,149)
        // on the slide and reverses the inner turn.
        string inner = Group(4, 60, 45, 240, 160, 90, 0, 1, Triangle(30, 40, 0));
        AssertSameTriangle(Triangle(181, 134, 270, 1, 1), Group(3, 36, 54, 360, 240, 0, 1, 0, inner));

        static void AssertSameTriangle(string flat, string grouped)
        {
            PdfPage expected = RenderLinkPage(flat);
            PdfPage actual = RenderLinkPage(grouped);
            TestAssert.Contains("0.855 0.463 0.165 rg", expected.Content);
            TestAssert.Equal(expected.Content, actual.Content);
            TestAssert.Equal(expected.Annotations.Single(), actual.Annotations.Single());
        }

        static string Triangle(int x, int y, int angle, int flipH = 0, int flipV = 0) => $$"""
            <p:sp><p:nvSpPr><p:cNvPr id="2" name="Linked triangle"><a:hlinkClick r:id="link"/></p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr><a:xfrm rot="{{angle * 60000}}" flipH="{{flipH}}" flipV="{{flipV}}"><a:off x="{{x * 12700}}" y="{{y * 12700}}"/><a:ext cx="1524000" cy="381000"/></a:xfrm>
              <a:prstGeom prst="rtTriangle"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="DA762A"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>
            """;

        static string Group(int id, int x, int y, int width, int height, int angle, int flipH, int flipV, string child) => $$"""
            <p:grpSp><p:nvGrpSpPr><p:cNvPr id="{{id}}" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
              <p:grpSpPr><a:xfrm rot="{{angle * 60000}}" flipH="{{flipH}}" flipV="{{flipV}}"><a:off x="{{x * 12700}}" y="{{y * 12700}}"/><a:ext cx="{{width * 12700}}" cy="{{height * 12700}}"/>
              <a:chOff x="0" y="0"/><a:chExt cx="{{width * 12700}}" cy="{{height * 12700}}"/></a:xfrm></p:grpSpPr>{{child}}</p:grpSp>
            """;
    }

    public static void PptxUnrotatedFramePaintersKeepLinkFallback()
    {
        foreach (bool chart in new[] { false, true })
        {
            var ordinary = RenderGraphicFrameLinkPage(chart, 0, 90);
            var rotated = RenderGraphicFrameLinkPage(chart, 90, 90);
            TestAssert.Equal(ordinary.Content, rotated.Content);
            AssertFrame(new PdfRectangle(90, 425, 120, 30), rotated.Annotations.Single());
        }
    }

    public static void PptxNodeHyperlinksKeepOnlyPhysicalSlideCoverage()
    {
        // The rotated 120x30pt shape occupies x=695..725 on a 720pt slide.
        var rotated = RenderAffineLinkPage(90, false, grouped: false, left: 650);
        AssertFrame(new PdfRectangle(695, 380, 25, 120), rotated.Annotations.Single());
        TestAssert.Equal(0, RenderAffineLinkPage(90, false, grouped: false, left: 690).Annotations.Count);

        foreach (bool chart in new[] { false, true })
        {
            // The chart and table retain their existing unrotated frame.
            var partial = RenderGraphicFrameLinkPage(chart, 90, 700);
            AssertFrame(new PdfRectangle(700, 425, 20, 30), partial.Annotations.Single());
            TestAssert.Equal(0, RenderGraphicFrameLinkPage(chart, 90, 730).Annotations.Count);
        }
    }

    public static void PptxRotatedTextPaintKeepsDeclaredDeviceClip()
    {
        var prepare = typeof(PptxRenderer).GetMethod("PrepareTextPaint",
            System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)
            ?? throw new InvalidOperationException("Expected shared text paint setup.");
        foreach (var sample in new[] {
            (Angle: 0d, FlipH: false, FlipV: false, Left: 10d, Bottom: 20d),
            (Angle: -90d, FlipH: false, FlipV: false, Left: 10d, Bottom: 20d),
            (Angle: 45d, FlipH: false, FlipV: false, Left: 10d, Bottom: 20d),
            (Angle: 45d, FlipH: true, FlipV: false, Left: 10d, Bottom: 20d),
            // Unrotated flips retain their existing local-clip convention.
            (Angle: 0d, FlipH: true, FlipV: false, Left: 160d, Bottom: 20d),
            (Angle: 0d, FlipH: false, FlipV: true, Left: 10d, Bottom: 340d)
        })
        {
            var run = new PptxRenderer.TextRun("", 0, 0, 0, 0, 10, 20, 30, 40, 12, 0, 0,
                new RgbColor(0, 0, 0), 1, null, false, false, false, false, true,
                PptxRenderer.TextAlignment.Center, null, sample.Angle, 100, 200, sample.FlipH, sample.FlipV, false, null, false);
            var graphics = new PdfGraphicsBuilder();
            graphics.SaveState(); prepare.Invoke(null, [graphics, run]); graphics.RestoreState();
            string[] lines = graphics.ToString().Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
            int clipAt = Array.FindIndex(lines, line => line.EndsWith(" re W* n", StringComparison.Ordinal));
            int matrixAt = Array.FindIndex(lines, line => line.EndsWith(" cm", StringComparison.Ordinal));
            double[] clip = lines[clipAt].Split(' ').Take(4).Select(value => double.Parse(value, CultureInfo.InvariantCulture)).ToArray();
            double[] matrix = matrixAt >= 0 && matrixAt < clipAt
                ? lines[matrixAt].Split(' ').Take(6).Select(value => double.Parse(value, CultureInfo.InvariantCulture)).ToArray()
                : [1, 0, 0, 1, 0, 0];
            var expected = new[] { (sample.Left, sample.Bottom), (sample.Left + 30, sample.Bottom),
                (sample.Left + 30, sample.Bottom + 40), (sample.Left, sample.Bottom + 40) };
            foreach (var point in new[] { (clip[0], clip[1]), (clip[0] + clip[2], clip[1]),
                (clip[0] + clip[2], clip[1] + clip[3]), (clip[0], clip[1] + clip[3]) })
            {
                double x = matrix[0] * point.Item1 + matrix[2] * point.Item2 + matrix[4];
                double y = matrix[1] * point.Item1 + matrix[3] * point.Item2 + matrix[5];
                TestAssert.True(expected.Any(corner => Math.Abs(corner.Item1 - x) < .001 && Math.Abs(corner.Item2 - y) < .001),
                    "Every emitted clip corner must match the declared device frame, including oblique rotation.");
            }
        }
    }

    private static void AssertFrame(PdfRectangle expected, PdfLinkAnnotation actual)
    {
        TestAssert.Equal("https://example.invalid/node", actual.Uri);
        TestAssert.True(Math.Abs(expected.X - actual.X) < .001 && Math.Abs(expected.Y - actual.Y) < .001 &&
            Math.Abs(expected.Width - actual.Width) < .001 && Math.Abs(expected.Height - actual.Height) < .001,
            $"Node link must cover the independently specified transformed frame {expected}; got {actual}.");
    }

    private static PdfPage RenderAffineLinkPage(int angle, bool flip, bool grouped, int left = 90)
    {
        string shape = AffineLinkRectangle(angle, flip, left, 85, 120, 30);
        return RenderLinkPage(grouped ? ScaleAffineLinkChildren(shape) : shape);
    }

    private static string AffineLinkRectangle(double angle, bool flip, int x, int y, int width, int height,
        int id = 2, string color = "FF0000", bool linked = true, string body = "")
    {
        string click = linked ? """<a:hlinkClick r:id="link"/>""" : "";
        return $$"""
            <p:sp><p:nvSpPr><p:cNvPr id="{{id}}" name="Frame">{{click}}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr><a:xfrm rot="{{(long)Math.Round(angle * 60000d)}}" flipH="{{(flip ? "1" : "0")}}"><a:off x="{{x * 12700}}" y="{{y * 12700}}"/><a:ext cx="{{width * 12700}}" cy="{{height * 12700}}"/></a:xfrm>
              <a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="{{color}}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>{{body}}</p:sp>
            """;
    }

    private static string ScaleAffineLinkChildren(string children, int id = 3, int inputWidth = 240,
        int offsetX = 36, int offsetY = 54, int outputWidth = 480, int angle = 0,
        int inputHeight = 300, int outputHeight = 300, int childX = 0, int childY = 0, bool hasChildFrame = true)
    {
        string childFrame = hasChildFrame
            ? $"""<a:chOff x="{childX * 12700}" y="{childY * 12700}"/><a:chExt cx="{inputWidth * 12700}" cy="{inputHeight * 12700}"/>"""
            : "";
        return $$"""
            <p:grpSp><p:nvGrpSpPr><p:cNvPr id="{{id}}" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm rot="{{angle * 60000}}">
            <a:off x="{{offsetX * 12700}}" y="{{offsetY * 12700}}"/><a:ext cx="{{outputWidth * 12700}}" cy="{{outputHeight * 12700}}"/>
            {{childFrame}}
            </a:xfrm></p:grpSpPr>{{children}}</p:grpSp>
            """;
    }

    private static PdfPage RenderGraphicFrameLinkPage(bool chart, int angle, int left)
    {
        string data = chart
            ? "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"chart\"/></a:graphicData>"
            : "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\"><a:tbl><a:tblGrid><a:gridCol w=\"1524000\"/></a:tblGrid><a:tr h=\"381000\"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr><a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill></a:tcPr></a:tc></a:tr></a:tbl></a:graphicData>";
        Dictionary<string, string>? extra = chart ? new() {
            ["ppt/charts/chart1.xml"] = "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart><c:plotArea><c:pieChart><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/><c:val><c:numLit><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>"
        } : null;
        string frame = $"""
            <p:graphicFrame>
              <p:nvGraphicFramePr><p:cNvPr id="2" name="Frame"><a:hlinkClick r:id="link"/></p:cNvPr><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
              <p:xfrm rot="{angle * 60000}"><a:off x="{left * 12700}" y="1079500"/><a:ext cx="1524000" cy="381000"/></p:xfrm>
              <a:graphic>{data}</a:graphic>
            </p:graphicFrame>
            """;
        return RenderLinkPage(frame, extra, chart
            ? "<Relationship Id=\"chart\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart1.xml\"/>"
            : "");
    }

    private static PdfPage RenderLinkPage(string shape, Dictionary<string, string>? extra = null, string extraRelationships = "")
    {
        var parts = new Dictionary<string, string> {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/slides/_rels/slide1.xml.rels"] = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"link\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://example.invalid/node\" TargetMode=\"External\"/>" + extraRelationships + "</Relationships>",
            ["ppt/slides/slide1.xml"] = $"<p:sld xmlns:p=\"{OoxNamespaces.PresentationNamespace}\" xmlns:a=\"{OoxNamespaces.DrawingNamespace}\" xmlns:r=\"{OoxNamespaces.RelationshipsNamespace}\"><p:cSld><p:spTree>{shape}</p:spTree></p:cSld></p:sld>"
        };
        if (extra is not null) foreach (var part in extra) parts.Add(part.Key, part.Value);
        using var input = TestFixtures.CreateZipPackage(parts);
        using var package = OoxPackage.Open(input, default);
        var diagnostics = new List<OoxPdfDiagnostic>();
        var document = new PptxReader().Read(package, default, diagnostics.Add);
        var page = new PptxRenderer(new TestFaceFontResolver()).RenderPagesAsync(document, package, diagnostics.Add, default).ToBlockingEnumerable().Single();
        TestAssert.Equal(0, diagnostics.Count);
        return page;
    }
}
