using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static class PptxTypographyTests
{
    public static void PptxTextConversionUsesCustomFontResolver()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld>
                    <p:spTree>
                      <p:sp>
                        <p:spPr>
                          <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/></a:xfrm>
                          <a:prstGeom prst="rect"/>
                          <a:noFill/>
                        </p:spPr>
                        <p:txBody>
                          <a:bodyPr/>
                          <a:lstStyle/>
                          <a:p><a:r><a:rPr lang="en-US" sz="2400"><a:latin typeface="ResolverProbe"/></a:rPr><a:t>resolver probe</a:t></a:r></a:p>
                        </p:txBody>
                      </p:sp>
                    </p:spTree>
                  </p:cSld>
                </p:sld>
                """
        });
        PublicApiTests.AssertCustomFontRenders(input, "resolver probe");
    }

    // Office drops out-of-frame clip lines whole (anchor-overflow reference:
    // 5 emitted operations, no Clip two), so a 24pt line that does not fit
    // the 12pt clip rectangle emits no text operation.
    public static void PptxSyntheticTextClipDropsLineWithBaselineOutsideClip()
    {
        using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld>
                    <p:spTree>
                      <p:sp>
                        <p:spPr>
                          <a:xfrm><a:off x="914400" y="0"/><a:ext cx="3657600" cy="152400"/></a:xfrm>
                          <a:prstGeom prst="rect"/>
                          <a:noFill/>
                        </p:spPr>
                        <p:txBody>
                          <a:bodyPr vertOverflow="clip" lIns="0" tIns="0" rIns="0" bIns="0"/>
                          <a:lstStyle/>
                          <a:p><a:r><a:rPr lang="en-US" sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>clipped cap</a:t></a:r></a:p>
                        </p:txBody>
                      </p:sp>
                    </p:spTree>
                  </p:cSld>
                </p:sld>
                """
        });
        using var package = OoxPackage.Open(input, default);
        var document = new PptxReader().Read(package, default);
        PdfPage page = new PptxRenderer(new TestFaceFontResolver())
            .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
        TestAssert.Contains(" W* n", page.Content);
        TestAssert.True(!Regex.IsMatch(page.Content, @"(?m)\b(?:Tj|TJ)[ \t]*\r?$"),
            "A clipped line must emit no text show.");
    }

    public static void PptxSyntheticRotatedTextBoxProducesTransform()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm rot="1800000"><a:off x="2743200" y="1828800"/><a:ext cx="3657600" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="3200"><a:latin typeface="Arial"/></a:rPr><a:t>Rotated text</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0.866025 -0.5 0.5 0.866025", pdf);
        TestAssert.Contains("0052", pdf);
    }

    public static void PptxTransparentGlyphOutlinesKeepSyntheticAdvancesAndShear()
    {
        using MemoryStream input = CreateOutlineDeck(
            OutlineText(100, bold: false, italic: false) +
            OutlineText(200, bold: true, italic: false) +
            OutlineText(300, bold: false, italic: true) +
            OutlineText(400, bold: true, italic: true));
        using var output = new MemoryStream();
        OoxPdfConverter.Convert(input, output, new OoxPdfOptions
        {
            InputKind = OoxPdfInputKind.Pptx,
            FontResolver = new PortableRenderingTests.PinnedResolver(),
            ConversionLimits = new OoxConversionLimits { MaxPdfFontBytesPerConversion = 0 }
        });

        string pdf = Encoding.ASCII.GetString(output.ToArray());
        TestAssert.DoesNotContain("/FontFile2", pdf);
        TestAssert.DoesNotContain("/ToUnicode", pdf);
        TestAssert.DoesNotContain(" Tf", pdf);
        TestAssert.DoesNotContain(" Tr", pdf);
        string[] runs = pdf.Split("/GS45000F100000S gs", StringSplitOptions.None);
        TestAssert.Equal(5, runs.Length);
        (double X, double Y)[][] regular = ReadContours(runs[1]);
        // At 36pt the synthetic-bold spacing correction is 0.252pt per pair.
        CheckStyle(regular, ReadContours(runs[2]), tightening: 0.252d, shear: 0d);
        CheckStyle(regular, ReadContours(runs[3]), tightening: 0d, shear: 0.213d);
        CheckStyle(regular, ReadContours(runs[4]), tightening: 0.252d, shear: 0.213d);

        static (double X, double Y)[][] ReadContours(string run)
        {
            var contours = new List<(double X, double Y)[]>();
            var points = new List<(double X, double Y)>();
            string[] operations = run.Split('\n', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
            TestAssert.Equal("0.2 0.4 0.6 rg", operations[0]);
            int fill = Array.IndexOf(operations, "f");
            TestAssert.True(fill > 1 && fill + 1 < operations.Length && operations[fill + 1] == "Q", "The authored glyphs must use a filled path scoped to the authored alpha.");
            TestAssert.Equal(4, operations.Take(fill).Count(op => op.EndsWith(" m", StringComparison.Ordinal)));
            foreach (string operation in operations.AsSpan(1, fill - 1))
            {
                if (operation == "h")
                {
                    contours.Add(points.ToArray());
                    points.Clear();
                    continue;
                }

                string[] args = operation.Split(' ');
                TestAssert.True(args[^1] is "m" or "l" or "c", "Expected only glyph path operators before fill.");
                for (int i = 0; i < args.Length - 1; i += 2)
                {
                    points.Add((double.Parse(args[i], CultureInfo.InvariantCulture),
                        double.Parse(args[i + 1], CultureInfo.InvariantCulture)));
                }
            }
            TestAssert.Equal(0, points.Count);
            TestAssert.Equal(4, contours.Count); // Two closed contours per DejaVu Sans O.
            TestAssert.True(contours.All(contour => contour.Length > 10), "Every O must retain both full curved contours.");
            return contours.ToArray();
        }

        static void CheckStyle((double X, double Y)[][] plain, (double X, double Y)[][] styled, double tightening, double shear)
        {
            var plainOrigin = plain[0][0];
            var styledOrigin = styled[0][0];
            for (int contour = 0; contour < plain.Length; contour++)
            {
                TestAssert.Equal(plain[contour].Length, styled[contour].Length);
                for (int i = 0; i < plain[contour].Length; i++)
                {
                    double dy = plain[contour][i].Y - plainOrigin.Y;
                    double x = plain[contour][i].X - plainOrigin.X + dy * shear;
                    if (contour >= 2) x -= tightening; // Move only the second O.
                    TestAssert.True(Math.Abs(dy - (styled[contour][i].Y - styledOrigin.Y)) <= 0.003d,
                        "Synthetic styling must preserve each contour's vertical geometry.");
                    TestAssert.True(Math.Abs(x - (styled[contour][i].X - styledOrigin.X)) <= 0.003d,
                        $"Contour {contour}, point {i} must preserve the authored shear {shear} and pair tightening {tightening}.");
                }
            }
        }
    }

    public static void PptxOutlineAndOpaqueTextPublishOnlyTheUsedFont()
    {
        using MemoryStream input = CreateOutlineDeck(
            OutlineText(100, bold: false, italic: true) +
            OutlineText(200, bold: false, italic: false, transparent: false));
        using OoxPackage package = OoxPackage.Open(input, default);
        var document = new PptxReader().Read(package, default);
        var renderer = new PptxRenderer(new PortableRenderingTests.PinnedResolver());
        PdfPage page = renderer.RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();

        PdfFontResource font = page.Fonts.Single();
        TestAssert.Equal(1, page.Content.Split('\n').Count(line => line.TrimEnd().EndsWith(" Tf", StringComparison.Ordinal)));
        TestAssert.Contains($"/{font.ResourceName} 36 Tf", page.Content);
        TestAssert.Equal(1, page.Content.Split('\n').Count(line => line.Trim() == "f"));
        TestAssert.True(page.Content.Contains("> Tj", StringComparison.Ordinal) ||
            page.Content.Contains("] TJ", StringComparison.Ordinal), "The opaque text must still use the retained font.");
    }

    private static string OutlineText(int y, bool bold, bool italic, bool transparent = true)
    {
        int offset = y * 12700;
        int alpha = transparent ? 45000 : 100000;
        return $$"""
            <p:sp>
              <p:spPr><a:xfrm><a:off x="914400" y="{{offset}}"/><a:ext cx="3657600" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
              <p:txBody>
                <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/>
                <a:p><a:r><a:rPr sz="3600" b="{{(bold ? 1 : 0)}}" i="{{(italic ? 1 : 0)}}">
                  <a:solidFill><a:srgbClr val="336699"><a:alpha val="{{alpha}}"/></a:srgbClr></a:solidFill>
                  <a:latin typeface="DejaVu Sans"/>
                </a:rPr><a:t>OO</a:t></a:r></a:p>
              </p:txBody>
            </p:sp>
            """;
    }

    private static MemoryStream CreateOutlineDeck(string shapes) => TestFixtures.CreateZipPackage(new Dictionary<string, string>
    {
        ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
        ["_rels/.rels"] = PptxTests.PackageRelationship(),
        ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
        ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
        ["ppt/slides/slide1.xml"] = $$"""
            <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:cSld><p:spTree>{{shapes}}</p:spTree></p:cSld>
            </p:sld>
            """
    });

    public static void PptxSyntheticFlippedRotatedTextBoxKeepsTextReadable()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm rot="10800000" flipV="1"><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" anchor="ctr"/>
                      <a:lstStyle/>
                      <a:p><a:r><a:rPr sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>Flipped text</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0046", pdf);
        TestAssert.True(!Regex.IsMatch(pdf, @"-1\s+-?0\s+-?0\s+-1\s+[0-9.]+\s+[0-9.]+\s+cm"), "Flipped rotated text should not be rendered upside down.");
    }

    public static void PptxOrdinaryShapeTextIgnoresHorizontalFlipAndFollowsVerticalTurn()
    {
        const string label = "Rb";
        const string foreground = """
            <p:sp><p:spPr>
              <a:xfrm><a:off x="6578600" y="2857500"/><a:ext cx="914400" cy="673100"/></a:xfrm>
              <a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
              <a:ln><a:noFill/></a:ln>
            </p:spPr></p:sp>
            """;
        foreach (int angle in new[] { 0, 30 })
        {
            // T8 pairs each horizontal flip with the same authored rectangle
            // and measured text turn, including the oblique shape rotation.
            var plain = PortableRenderingTests.ReadPaintedSourceLabel(RenderRectangleText(label, angle), label);
            string panel = angle == 0 ? foreground : "";
            PdfPage horizontalPage = RenderRectangleText(label, angle, flipH: true, composeShapes: shape => shape + panel);
            PdfPage groupedHorizontal = RenderRectangleText(label, angle, flipH: true,
                composeShapes: shape => WrapRectangleTextProbe(shape) + panel);
            TestAssert.Equal(horizontalPage.Content, groupedHorizontal.Content);
            foreach (string zeroRotation in new[] { "0", "+0" })
            {
                PdfPage explicitZero = RenderRectangleText(label, angle, flipH: true,
                    composeShapes: shape => shape + panel, bodyRotation: zeroRotation);
                TestAssert.Equal(horizontalPage.Content, explicitZero.Content);
                PortableRenderingTests.ReadPaintedSourceLabel(explicitZero, label);
            }
            var horizontal = PortableRenderingTests.ReadPaintedSourceLabel(groupedHorizontal, label);
            PdfPage verticalPage = RenderRectangleText(label, angle, flipV: true);
            var vertical = PortableRenderingTests.ReadPaintedSourceLabel(verticalPage, label);
            PdfPage bothPage = RenderRectangleText(label, angle, flipH: true, flipV: true);
            PdfPage groupedBoth = RenderRectangleText(label, angle, flipH: true, flipV: true, composeShapes: WrapRectangleTextProbe);
            TestAssert.Equal(bothPage.Content, groupedBoth.Content);
            var both = PortableRenderingTests.ReadPaintedSourceLabel(groupedBoth, label);
            TestAssert.True(plain.SequenceEqual(horizontal), "The horizontal flip leaves both glyph origins and ink unchanged.");
            TestAssert.True(vertical.SequenceEqual(both), "The vertical half-turn survives when both flip flags are authored.");
            PdfPage malformed = RenderRectangleText(label, angle, flipH: true, bodyRotation: "invalid");
            TestAssert.Equal(verticalPage.Content, malformed.Content);

            var plainAdvance = plain[1].Origin - plain[0].Origin;
            var verticalAdvance = vertical[1].Origin - vertical[0].Origin;
            double radians = Math.PI * angle / 180d;
            TestAssert.True(Math.Abs(plainAdvance.X / plainAdvance.Length() - Math.Cos(radians)) < .001 &&
                Math.Abs(plainAdvance.Y / plainAdvance.Length() + Math.Sin(radians)) < .001 &&
                (plainAdvance + verticalAdvance).Length() < .02,
                "The emitted glyphs follow the shape angle and its measured vertical half-turn.");
        }
    }

    private static string WrapRectangleTextProbe(string shape)
    {
        const int x = 180 * 12_700;
        const int y = 120 * 12_700;
        const int dx = 5 * 12_700;
        const int dy = 8 * 12_700;
        string local = shape.Replace($"""<a:off x="{x}" y="{y}"/>""",
            $"""<a:off x="{x - dx}" y="{y - dy}"/>""", StringComparison.Ordinal);
        return WrapTypographyShapeInGroup(local, x, y, 400 * 12_700, 160 * 12_700, dx, dy);
    }

    public static void PptxUprightQuarterTurnsUseTheCenteredSwappedTextFrame()
    {
        const string label = "Rotation";
        var original = PortableRenderingTests.ReadPaintedSourceLabel(RenderRectangleText(label, 0), label);
        var centeredSwap = PortableRenderingTests.ReadPaintedSourceLabel(
            RenderRectangleText(label, 0, swappedFrame: true), label);
        TestAssert.Equal(label.Length, original.Count);
        TestAssert.Equal(label.Length, centeredSwap.Count);
        TestAssert.True(Math.Abs(centeredSwap[0].Origin.X - original[0].Origin.X - 120d) < .001,
            "The 400 by 160 point native rectangle moves the left edge inward by 120 points.");

        foreach (int angle in new[] { 0, 30, 90, 180, 270 })
        {
            PdfPage uprightPage = RenderRectangleText(label, angle, upright: true);
            var upright = PortableRenderingTests.ReadPaintedSourceLabel(uprightPage, label);
            TestAssert.True((angle is 90 or 270 ? centeredSwap : original).SequenceEqual(upright),
                $"The painted upright glyphs at {angle} degrees match the equivalent unturned frame.");
            if (angle is 90 or 270)
            {
                PdfPage explicitZero = RenderRectangleText(label, angle, upright: true, bodyRotation: "0");
                TestAssert.Equal(uprightPage.Content, explicitZero.Content);
            }
        }
    }

    private static PdfPage RenderRectangleText(string label, int angle, bool flipH = false, bool flipV = false,
        bool upright = false, bool swappedFrame = false, Func<string, string>? composeShapes = null,
        string? bodyRotation = null)
    {
        string rotationAttribute = bodyRotation is null ? "" : $""" rot="{bodyRotation}" """;
        string shape = $$"""
            <p:sp>
                <p:spPr>
                    <a:xfrm rot="{{angle * 60000}}" flipH="{{(flipH ? 1 : 0)}}" flipV="{{(flipV ? 1 : 0)}}">
                        <a:off x="{{(swappedFrame ? 3810000 : 2286000)}}" y="{{(swappedFrame ? 0 : 1524000)}}"/>
                        <a:ext cx="{{(swappedFrame ? 2032000 : 5080000)}}" cy="{{(swappedFrame ? 5080000 : 2032000)}}"/>
                    </a:xfrm>
                    <a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln>
                </p:spPr>
                <p:txBody>
                    <a:bodyPr anchor="t" wrap="square" lIns="0" rIns="0" tIns="0" bIns="0" upright="{{(upright ? 1 : 0)}}"{{rotationAttribute}}/><a:lstStyle/>
                    <a:p><a:pPr algn="l"/><a:r><a:rPr sz="4000"><a:latin typeface="Arial"/></a:rPr><a:t>{{label}}</a:t></a:r></a:p>
                </p:txBody>
            </p:sp>
            """;
        using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = $$"""
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                    <p:cSld><p:spTree>{{composeShapes?.Invoke(shape) ?? shape}}</p:spTree></p:cSld>
                </p:sld>
                """
        });
        using var package = OoxPackage.Open(input, default);
        var document = new PptxReader().Read(package, default);
        return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
            .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
    }

    public static void PptxSyntheticBodyPrRotationAddsToShapeTextTransform()
    {
        const string label = "Rotated text";
        const int shapeRotation = 1800000;
        foreach (int bodyRotation in new[] { 0, -shapeRotation, 900000 })
        {
            PdfPage combined = Render(shapeRotation, bodyRotation);
            PdfPage equivalent = Render(shapeRotation + bodyRotation, null);
            TestAssert.Equal(equivalent.Content, combined.Content);
            TestAssert.Equal(label.Count(character => !char.IsWhiteSpace(character)),
                PortableRenderingTests.ReadPaintedSourceLabel(combined, label).Count);
        }

        static PdfPage Render(int shapeAngle, int? bodyAngle)
        {
            string shapeRotationValue = shapeAngle.ToString(CultureInfo.InvariantCulture);
            string bodyRotationAttribute = bodyAngle is int angle
                ? $" rot=\"{angle.ToString(CultureInfo.InvariantCulture)}\"" : "";
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
                ["_rels/.rels"] = PptxTests.PackageRelationship(),
                ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
                ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
                ["ppt/slides/slide1.xml"] = $$"""
                    <?xml version="1.0" encoding="UTF-8"?>
                    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:cSld><p:spTree><p:sp>
                        <p:spPr><a:xfrm rot="{{shapeRotationValue}}"><a:off x="2743200" y="1828800"/><a:ext cx="3657600" cy="914400"/></a:xfrm>
                          <a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
                        <p:txBody>
                          <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" anchor="t"{{bodyRotationAttribute}}/>
                          <a:lstStyle/>
                          <a:p><a:r><a:rPr sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>{{label}}</a:t></a:r></a:p>
                        </p:txBody>
                      </p:sp></p:spTree></p:cSld>
                    </p:sld>
                    """
            });
            using var package = OoxPackage.Open(input, default);
            var document = new PptxReader().Read(package, default);
            return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
        }
    }

    public static void PptxFittingStackedWordArtKeepsUprightGlyphsAtTheAuthoredEdge()
    {
        const string label = "Wxyz";
        const string uri = VerticalProbeUri;
        var left = PortableRenderingTests.ReadPaintedSourceLabel(RenderVerticalTextProbe("wordArtVert"), label);
        var right = PortableRenderingTests.ReadPaintedSourceLabel(RenderVerticalTextProbe("wordArtVertRtl"), label);
        var insetLeft = PortableRenderingTests.ReadPaintedSourceLabel(RenderVerticalTextProbe("wordArtVert", insets: true), label);
        var rightInsetPage = RenderVerticalTextProbe("wordArtVertRtl", insets: true);
        var insetRight = PortableRenderingTests.ReadPaintedSourceLabel(rightInsetPage, label);
        TestAssert.Equal(rightInsetPage.Content, RenderVerticalTextProbe("wordArtVertRtl", insets: true, split: true).Content);
        var linked = RenderVerticalTextProbe("wordArtVertRtl", insets: true, split: true, link: true);
        var linkedGlyphs = PortableRenderingTests.ReadPaintedSourceLabel(linked, label);
        var rotated = PortableRenderingTests.ReadPaintedSourceLabel(RenderVerticalTextProbe("vert"), label);

        for (int i = 0; i < label.Length; ++i)
        {
            // T6 slides 17, 29, 43 and 46 originate at physical x=12 and y=150,
            // with native column lefts 12, 138.54, 25 and 185.54pt.
            TestAssert.True(left[i].Origin.X is >= 12f and < 32f && right[i].Origin.X is > 136f and < 162f,
                "Each stack starts at its native side of the frame.");
            TestAssert.True(Math.Abs(left[i].Origin.Y - right[i].Origin.Y) < .001,
                "Changing the stack direction preserves the flow axis.");
            TestAssert.True(Math.Abs(insetLeft[i].Origin.X - left[i].Origin.X - 13) < .001 &&
                Math.Abs(insetRight[i].Origin.X - right[i].Origin.X - 47) < .001,
                "The column follows the authored inset at its owning edge.");
            TestAssert.True(Math.Abs(insetLeft[i].Origin.Y - left[i].Origin.Y + 20) < .001 &&
                Math.Abs(insetRight[i].Origin.Y - right[i].Origin.Y + 20) < .001,
                "Both directions follow the physical top inset.");
            TestAssert.True(i == 0 || left[i - 1].Origin.Y - left[i].Origin.Y > 18,
                "The upright glyphs advance down the slide.");
            TestAssert.Equal(insetRight[i].Origin, linkedGlyphs[i].Origin);
        }
        TestAssert.True(left.Max(glyph => glyph.Origin.X) - left.Min(glyph => glyph.Origin.X) > 2,
            "The upright glyphs are individually centered in the stack.");
        TestAssert.True(rotated.Max(glyph => glyph.Origin.X) - rotated.Min(glyph => glyph.Origin.X) < .001,
            "Ordinary vertical text remains one rotated line.");
        TestAssert.True(linked.Annotations.Count == 2 && linked.Annotations.All(annotation => annotation.Uri == uri),
            "The two spans from the second source run retain that run's destination.");
        TestAssert.True(linked.Annotations.All(annotation => annotation.X >= 184 && annotation.X + annotation.Width <= 209),
            "The linked stack is bounded at the inset right edge.");
        TestAssert.True(linked.Annotations.Zip(linkedGlyphs.Skip(2)).All(pair =>
            Math.Abs(pair.First.X - pair.Second.Origin.X) < .001 &&
            pair.First.Y <= pair.Second.Origin.Y && pair.First.Y + pair.First.Height >= pair.Second.Origin.Y),
            "The link hit area follows each painted glyph.");
    }

    public static void PptxWrappedStackedWordArtUsesFaceCellsInBothDirections()
    {
        const string label = "Wxyzabcdefghijklmnop";
        const string fittingLabel = "Wxyz";
        const string square = """lIns="0" rIns="0" tIns="0" bIns="0" wrap="square" """;
        const string noWrap = """lIns="0" rIns="0" tIns="0" bIns="0" wrap="none" """;
        const int shapeWidth = 220 * 12_700;
        // T11's Arial cell is 23.46pt in a 240pt frame. Keep the independent
        // ten-cell threshold with the pinned DejaVu Sans file (24.4453125pt).
        const int shapeHeight = 245 * 12_700;
        const double cellSide = 24.4453125;
        const double cellBaselineOffset = cellSide - 483d / 2048d * 18d;
        string runs = VerticalProbeRun(label);
        string firstRun = VerticalProbeRun(label[..9]);
        PdfPage leftPage = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, square, runs);
        PdfPage rightPage = RenderVerticalTextProbe("wordArtVertRtl", shapeWidth, shapeHeight, square, runs);
        PdfPage linkedPage = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, square,
            firstRun + VerticalProbeRun(label[9..], link: true));
        TestAssert.Equal(leftPage.Content, RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, square,
            firstRun + VerticalProbeRun(label[9..])).Content);

        var left = PortableRenderingTests.ReadPaintedSourceLabel(leftPage, label);
        var right = PortableRenderingTests.ReadPaintedSourceLabel(rightPage, label);
        var linked = PortableRenderingTests.ReadPaintedSourceLabel(linkedPage, label);
        TestAssert.Equal(label.Length, left.Count);
        TestAssert.Equal(label.Length, right.Count);
        for (int i = 0; i < label.Length; ++i)
        {
            int column = i / 10;
            double expectedBaseline = leftPage.Height - 150 - cellBaselineOffset - i % 10 * cellSide;
            TestAssert.True(Math.Abs(left[i].Origin.Y - expectedBaseline) < .02 &&
                Math.Abs(right[i].Origin.Y - expectedBaseline) < .02,
                "The two upright columns restart at the same top inset after ten glyphs.");
            TestAssert.True(Math.Abs(right[i].Origin.X - left[i].Origin.X - (220 - (2 * column + 1) * cellSide)) < .02 &&
                left[i].Origin.X >= 12 + column * cellSide - .02 &&
                left[i].Origin.X < 12 + (column + 1) * cellSide,
                "The same glyph is centered on the measured cell pitch from the two opposing frame edges.");
            TestAssert.Equal(left[i].Origin, linked[i].Origin);
        }

        TestAssert.True(linkedPage.Annotations.Count == 11 && linkedPage.Annotations.Zip(linked.Skip(9)).All(pair =>
            pair.First.Uri == VerticalProbeUri && Math.Abs(pair.First.X - pair.Second.Origin.X) < .02 &&
            pair.First.Y <= pair.Second.Origin.Y && pair.First.Y + pair.First.Height >= pair.Second.Origin.Y),
            "The linked source run keeps its glyph hit boxes across the column break.");

        string fittingRuns = VerticalProbeRun(fittingLabel);
        PdfPage fitting = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, square, fittingRuns);
        TestAssert.Equal(RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, noWrap, fittingRuns).Content,
            fitting.Content);
        var fittingInk = PortableRenderingTests.ReadPaintedSourceLabel(fitting, fittingLabel);
        for (int i = 0; i < fittingLabel.Length; ++i)
        {
            TestAssert.True(Math.Abs(left[i].Ink.Width - fittingInk[i].Ink.Width) < .02 &&
                Math.Abs(left[i].Ink.Height - fittingInk[i].Ink.Height) < .02,
                "Wrapping preserves the upright glyph ink and font size of the fitting stack.");
        }
    }

    public static void PptxFittingMixedSizeWordArtUsesEachRunFaceCell()
    {
        const string label = "Wxyz";
        const string noWrap = """lIns="0" rIns="0" tIns="0" bIns="0" wrap="none" """;
        const int shapeWidth = 220 * 12_700;
        const int shapeHeight = 140 * 12_700;
        // T11's mixed-size column uses each glyph's face cell and centers all
        // four glyphs in the widest cell. These metrics bind the portable face.
        const double cellSidePerPoint = 24.4453125 / 18d;
        const double descenderPerPoint = 483d / 2048d;
        double[] sizes = [12, 12, 28, 28];
        string firstRun = VerticalProbeRun("Wx", size: 1200);
        string runs = firstRun + VerticalProbeRun("yz", size: 2800);
        PdfPage page = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, noWrap, runs);
        PdfPage linkedPage = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, noWrap,
            firstRun + VerticalProbeRun("yz", link: true, size: 2800));
        PdfPage horizontalPage = RenderVerticalTextProbe("horz", shapeWidth, shapeHeight, noWrap, runs);
        var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, label);
        var linked = PortableRenderingTests.ReadPaintedSourceLabel(linkedPage, label);
        var horizontal = PortableRenderingTests.ReadPaintedSourceLabel(horizontalPage, label);
        var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page).ToArray();
        TestAssert.Equal(label.Length, glyphs.Count);
        TestAssert.Equal(label.Length, linked.Count);
        TestAssert.Equal(label.Length, horizontal.Count);
        TestAssert.Equal("W|x|y|z", string.Join('|', shows.Select(show => show.Text)));

        double cellTop = page.Height - 150;
        double columnSide = cellSidePerPoint * 28;
        for (int i = 0; i < label.Length; ++i)
        {
            double size = sizes[i];
            double cellSide = cellSidePerPoint * size;
            double advance = shows[i].Font.MeasureTextPoints(shows[i].Text, size, kerningEnabled: false);
            double expectedX = 12 + (columnSide - advance) / 2;
            double expectedY = cellTop - cellSide + descenderPerPoint * size;
            TestAssert.True(Math.Abs(glyphs[i].Origin.X - expectedX) < .02 &&
                Math.Abs(glyphs[i].Origin.Y - expectedY) < .02,
                $"The cell for {label[i]} places its origin at ({expectedX}, {expectedY}), " +
                $"but the PDF shows {glyphs[i].Origin}.");
            TestAssert.Equal(horizontal[i].Size, glyphs[i].Size);
            TestAssert.True(Math.Abs(glyphs[i].Ink.Width - horizontal[i].Ink.Width) < .02 &&
                Math.Abs(glyphs[i].Ink.Height - horizontal[i].Ink.Height) < .02,
                "Each glyph paints as upright ink at its authored size.");
            TestAssert.Equal(glyphs[i], linked[i]);
            cellTop -= cellSide;
        }

        TestAssert.Equal(0, page.Annotations.Count);
        TestAssert.True(linkedPage.Annotations.Count == 2 && linkedPage.Annotations.Zip(linked.Skip(2)).All(pair =>
            pair.First.Uri == VerticalProbeUri && Math.Abs(pair.First.X - pair.Second.Origin.X) < .02 &&
            pair.First.Y <= pair.Second.Origin.Y && pair.First.Y + pair.First.Height >= pair.Second.Origin.Y &&
            pair.First.Y + pair.First.Height < linked[1].Origin.Y),
            "Only the second source run owns links, with one hit box per painted glyph.");

        PdfPage shortPage = RenderVerticalTextProbe("wordArtVert", shapeWidth, 80 * 12_700, noWrap, runs);
        TestAssert.Contains("0 -1 1 0", shortPage.Content);
    }

    public static void PptxFittingStackedWordArtKeepsPaintInEquivalentSlideGroups()
    {
        const string label = "Wxyz";
        const string noWrap = """lIns="0" rIns="0" tIns="0" bIns="0" wrap="none" """;
        const int shapeWidth = 220 * 12_700;
        const int shapeHeight = 140 * 12_700;
        const int left = 12 * 12_700;
        const int top = 150 * 12_700;
        // The panel covers the rotated fallback at the right edge of the
        // frame. The upright column at the left edge stays visible.
        const string panel = """
            <p:sp><p:spPr>
              <a:xfrm><a:off x="2387600" y="1816100"/><a:ext cx="685800" cy="787400"/></a:xfrm>
              <a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
              <a:ln><a:noFill/></a:ln>
            </p:spPr></p:sp>
            """;
        string runs = VerticalProbeRun("Wx", size: 1200) + VerticalProbeRun("yz", link: true, size: 2800);
        PdfPage direct = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, noWrap, runs,
            composeShapes: shape => shape + panel);
        var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(direct, label);
        TestAssert.Equal(label.Length, glyphs.Count);
        TestAssert.True(glyphs.All(glyph => glyph.Ink.X + glyph.Ink.Width < 188),
            "The upright glyphs remain at the left of the foreground panel.");

        PdfPage neutral = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, noWrap, runs,
            composeShapes: shape => Wrap(shape, 0, 0, shapeWidth));
        PdfPage translated = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, noWrap, runs,
            composeShapes: shape => Wrap(shape, 5 * 12_700, 8 * 12_700, shapeWidth));
        TestAssert.Equal(direct.Content, neutral.Content);
        TestAssert.Equal(direct.Content, translated.Content);

        PdfPage nested = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, noWrap, runs,
            composeShapes: WrapNested);
        TestAssert.Equal(direct.Content, nested.Content);

        PdfPage explicitNoWarp = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, noWrap, runs,
            composeShapes: WrapNested, warpPreset: "textNoShape");
        TestAssert.Equal(nested.Content, explicitNoWarp.Content);
        TestAssert.Equal(2, explicitNoWarp.Annotations.Count);
        TestAssert.True(direct.Annotations.SequenceEqual(nested.Annotations) &&
            nested.Annotations.SequenceEqual(explicitNoWarp.Annotations) &&
            explicitNoWarp.Annotations.All(annotation => annotation.Uri == VerticalProbeUri),
            "The linked source glyphs keep their two hit boxes through explicit no-warp and group translation.");
        PortableRenderingTests.ReadPaintedSourceLabel(explicitNoWarp, label);

        PdfPage activeWarp = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, noWrap, runs,
            composeShapes: WrapNested, warpPreset: "textArchUp");
        TestAssert.Contains("0 -1 1 0", activeWarp.Content);

        PdfPage scaled = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, noWrap, runs,
            composeShapes: shape => Wrap(shape, 0, 0, shapeWidth * 2));
        TestAssert.Contains("0 -1 1 0", scaled.Content);

        // A unit scale after composition cannot hide two authored non-unit groups.
        PdfPage inverseScales = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, noWrap, runs,
            composeShapes: shape =>
            {
                string inner = WrapTypographyShapeInGroup(shape, left, top, shapeWidth, shapeHeight, childWidth: shapeWidth * 2);
                return WrapTypographyShapeInGroup(inner, left, top, shapeWidth, shapeHeight, groupWidth: shapeWidth * 2) + panel;
            });
        TestAssert.Contains("0 -1 1 0", inverseScales.Content);

        PdfPage defaultChildSize = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, noWrap, runs,
            composeShapes: shape => Wrap(shape, 0, 0, shapeWidth).Replace(
                $"""<a:chExt cx="{shapeWidth}" cy="{shapeHeight}"/>""", "", StringComparison.Ordinal));
        TestAssert.Contains("0 -1 1 0", defaultChildSize.Content);

        static string WrapNested(string shape)
        {
            string inner = WrapTypographyShapeInGroup(shape, left, top, shapeWidth, shapeHeight, 5 * 12_700, 8 * 12_700);
            return WrapTypographyShapeInGroup(inner, left, top, shapeWidth, shapeHeight, -5 * 12_700, -8 * 12_700) + panel;
        }

        static string Wrap(string shape, int dx, int dy, int groupWidth)
        {
            string local = shape.Replace($"""<a:off x="{left}" y="{top}"/>""",
                $"""<a:off x="{left - dx}" y="{top - dy}"/>""", StringComparison.Ordinal);
            return WrapTypographyShapeInGroup(local, left, top, shapeWidth, shapeHeight, dx, dy, groupWidth) + panel;
        }
    }

    private static string WrapTypographyShapeInGroup(string shape, int left, int top, int width, int height,
        int dx = 0, int dy = 0, int? groupWidth = null, int? childWidth = null) =>
        $"""
        <p:grpSp>
          <p:grpSpPr><a:xfrm>
            <a:off x="{left + dx}" y="{top + dy}"/><a:ext cx="{groupWidth ?? width}" cy="{height}"/>
            <a:chOff x="{left}" y="{top}"/><a:chExt cx="{childWidth ?? width}" cy="{height}"/>
          </a:xfrm></p:grpSpPr>
          {shape}
        </p:grpSp>
        """;

    public static void PptxStackedWordArtStartsOneColumnPerFittingParagraph()
    {
        const string label = "Wxyz";
        const string noWrap = """lIns="0" rIns="0" tIns="0" bIns="0" wrap="none" """;
        const int shapeWidth = 220 * 12_700;
        const int shapeHeight = 240 * 12_700;
        // T11 reads one four-letter column per paragraph, mirrored between
        // orientations. The portable DejaVu Sans face changes the cell size.
        const double cellSide = 24.4453125;
        const double baselineOffset = cellSide - 483d / 2048d * 18d;
        string run = VerticalProbeRun(label);
        string second = VerticalProbeParagraph(VerticalProbeRun(label, link: true));
        const string doubled = label + label;

        foreach (bool stacksRight in new[] { true, false })
        {
            string orientation = stacksRight ? "wordArtVert" : "wordArtVertRtl";
            PdfPage page = RenderVerticalTextProbe(orientation, shapeWidth, shapeHeight, noWrap, run, additionalParagraphs: second);
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, doubled);
            TestAssert.Equal(doubled.Length, glyphs.Count);
            double frameEdge = stacksRight ? 12 : 232 - cellSide;
            double step = stacksRight ? cellSide : -cellSide;

            for (int i = 0; i < label.Length; ++i)
            {
                double baseline = page.Height - 150 - baselineOffset - i * cellSide;
                TestAssert.True(glyphs[i].Origin.X >= frameEdge - .02 &&
                    glyphs[i].Origin.X < frameEdge + cellSide &&
                    Math.Abs(glyphs[i + label.Length].Origin.X - glyphs[i].Origin.X - step) < .02,
                    "Each paragraph owns a column at the expected side and pitch.");
                TestAssert.True(Math.Abs(glyphs[i].Origin.Y - baseline) < .02 &&
                    Math.Abs(glyphs[i + label.Length].Origin.Y - baseline) < .02,
                    "A new paragraph restarts the upright glyphs at the top inset.");
            }

            TestAssert.True(page.Annotations.Count == label.Length && page.Annotations.Zip(glyphs.Skip(label.Length)).All(pair =>
                pair.First.Uri == VerticalProbeUri && Math.Abs(pair.First.X - pair.Second.Origin.X) < .02 &&
                pair.First.Y <= pair.Second.Origin.Y && pair.First.Y + pair.First.Height >= pair.Second.Origin.Y),
                "Only the second paragraph's painted glyphs retain its destination.");
        }

        string third = VerticalProbeParagraph(run);
        PdfPage threeColumns = RenderVerticalTextProbe("wordArtVert", shapeWidth, shapeHeight, noWrap, run,
            additionalParagraphs: second + third);
        var all = PortableRenderingTests.ReadPaintedSourceLabel(threeColumns, doubled + label);
        TestAssert.True(Math.Abs(all[8].Origin.X - all[0].Origin.X - 2 * cellSide) < .02 &&
            Math.Abs(all[8].Origin.Y - all[0].Origin.Y) < .02,
            "A third fitting paragraph advances to the third column.");
    }

    public static void PptxFittingMongolianLatinTextStartsAtItsLeftAndTopInsets()
    {
        const string label = "Wxyz";
        var edge = PortableRenderingTests.ReadPaintedSourceLabel(RenderVerticalTextProbe("mongolianVert"), label);
        var inset = PortableRenderingTests.ReadPaintedSourceLabel(RenderVerticalTextProbe("mongolianVert", insets: true), label);
        var linkedPage = RenderVerticalTextProbe("mongolianVert", insets: true, split: true, link: true);
        var linked = PortableRenderingTests.ReadPaintedSourceLabel(linkedPage, label);
        var right = PortableRenderingTests.ReadPaintedSourceLabel(RenderVerticalTextProbe("vert", insets: true), label);

        // T6 slides 25 and 45 place the Latin block at (12,150) and (25,170)
        // in slide coordinates, with a 21.6pt column. Slide 41 uses the right lane.
        for (int i = 0; i < label.Length; ++i)
        {
            TestAssert.True(edge[i].Origin.X is >= 12f and <= 33.6f && inset[i].Origin.X is >= 25f and <= 46.6f,
                "The two fitting Latin runs paint in their native left lanes.");
            TestAssert.True(Math.Abs(inset[i].Origin.X - edge[i].Origin.X - 13) < .001 &&
                Math.Abs(inset[i].Origin.Y - edge[i].Origin.Y + 20) < .001,
                "The line follows the physical left and top insets.");
            TestAssert.True(Math.Abs(edge[i].Origin.X - edge[0].Origin.X) < .001 &&
                (i == 0 || edge[i - 1].Origin.Y > edge[i].Origin.Y),
                "The existing downward Latin run rotation is retained.");
            TestAssert.True(right[i].Origin.X is >= 187f and < 209f,
                "Ordinary vertical text retains the opposite stacking edge.");
            TestAssert.True(Math.Abs(inset[i].Origin.X - linked[i].Origin.X) < .001 &&
                Math.Abs(inset[i].Origin.Y - linked[i].Origin.Y) < .02,
                "Splitting the source run keeps the lane and glyph placement within PDF spacing precision.");
        }

        var link = linkedPage.Annotations.Single();
        TestAssert.Equal(VerticalProbeUri, link.Uri);
        TestAssert.True(link.X >= 23d && link.X + link.Width <= 49d &&
            linked[1].Origin.Y > link.Y + link.Height &&
            linked.Skip(2).All(glyph => glyph.Origin.X >= link.X - .02 && glyph.Origin.X <= link.X + link.Width + .02 &&
                glyph.Origin.Y >= link.Y - .02 && glyph.Origin.Y <= link.Y + link.Height + .02),
            $"The rotated hit rectangle follows only the linked source run. Rectangle: {link}. Glyphs: {string.Join(", ", linked.Select(glyph => glyph.Origin))}.");
    }

    public static void PptxFittingEastAsianLatinUsesPhysicalVerticalInsets()
    {
        const string label = "Wxyz";
        const string noInsets = """lIns="0" tIns="0" rIns="0" bIns="0" """;
        const string asymmetric = """lIns="165100" tIns="254000" rIns="38100" bIns="63500" """;
        const int shapeExtent = 200 * 12_700;
        const int edgeX = -168 * 12_700;

        // Native T6 pages 41 and 44 have the same box, physical inset origin,
        // and Latin draw. The equal-source zero-inset pair is pages 9 and 21.
        AssertEquivalent(noInsets, 152400);
        AssertEquivalent(asymmetric, 152400);
        PdfPage edge = AssertEquivalent(asymmetric, edgeX);
        string edgeRuns = VerticalProbeRun(label, link: true);
        PdfPage explicitNoWarp = RenderVerticalTextProbe("eaVert", shapeExtent, shapeExtent, asymmetric, edgeRuns,
            edgeX, warpPreset: "textNoShape");
        TestAssert.Equal(edge.Content, explicitNoWarp.Content);
        TestAssert.Equal(edge.Annotations.Single(), explicitNoWarp.Annotations.Single());
        PortableRenderingTests.ReadPaintedSourceLabel(explicitNoWarp, label);

        PdfPage activeWarp = RenderVerticalTextProbe("eaVert", shapeExtent, shapeExtent, asymmetric, edgeRuns,
            edgeX, warpPreset: "textArchUp");
        var clipped = TestAssert.Throws<InvalidOperationException>(() => PortableRenderingTests.ReadPaintedSourceLabel(activeWarp, label));
        TestAssert.Contains("Every source glyph must remain inside the paper and effective clips", clipped.Message);

        AssertLegacyPlacement("WΩ", "WΩ", shapeExtent);
        AssertLegacyPlacement("Alpha Bravo Charlie Delta", "Alpha", 111 * 12_700);

        PdfPage AssertEquivalent(string insets, int x)
        {
            string runs = VerticalProbeRun(label, link: true);
            PdfPage standard = RenderVerticalTextProbe("vert", shapeExtent, shapeExtent, insets, runs, x);
            PdfPage eastAsian = RenderVerticalTextProbe("eaVert", shapeExtent, shapeExtent, insets, runs, x);
            TestAssert.Equal(standard.Content, eastAsian.Content);
            TestAssert.Equal(standard.Annotations.Single(), eastAsian.Annotations.Single());
            TestAssert.Equal(VerticalProbeUri, eastAsian.Annotations.Single().Uri);
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(eastAsian, label);
            TestAssert.True(glyphs.All(glyph => glyph.Ink.X > 0),
                "The source-equivalent left-edge crop retains the full relocated label.");
            return eastAsian;
        }

        void AssertLegacyPlacement(string text, string firstLabel, int height)
        {
            string runs = VerticalProbeRun(text);
            var plain = PortableRenderingTests.ReadPaintedSourceLabel(
                RenderVerticalTextProbe("eaVert", shapeExtent, height, noInsets, runs), firstLabel);
            var inset = PortableRenderingTests.ReadPaintedSourceLabel(
                RenderVerticalTextProbe("eaVert", shapeExtent, height, asymmetric, runs), firstLabel);
            TestAssert.True(Math.Abs(inset[0].Origin.X - plain[0].Origin.X + 20) < .001 &&
                Math.Abs(inset[0].Origin.Y - plain[0].Origin.Y + 13) < .001,
                "Mixed-script and wrapped Latin placements keep their existing inset policy.");
        }
    }

    public static void PptxWrappedVerticalLatinKeepsVisibleWordsTogetherAndPreservesBreakSpaces()
    {
        string[] columns = ["Alpha Bravo ", "Charlie ", "Delta Echo ", "Foxtrot Golf ", "Hotel India ", "Juliet Kilo ", "Lima"];
        string label = string.Concat(columns);
        const int fontBoundHeight = 111 * 12_700;
        const int flowWidth = 300 * 12_700;
        const string noInsets = """lIns="0" tIns="0" rIns="0" bIns="0" wrap="square" """;

        // T6 slides 34, 35, 37 and 38 report these seven draw records. The
        // portable face needs 111pt where the donor's Arial needs 100pt.
        foreach (string orientation in new[] { "vert", "vert270", "eaVert", "mongolianVert" })
        {
            PdfPage page = RenderVerticalTextProbe(orientation, flowWidth, fontBoundHeight, noInsets, VerticalProbeRun(label));
            TestAssert.Equal(string.Join('|', columns), string.Join('|', DocxCommentsTests.ReadEmbeddedGlyphTextShows(page).Select(show => show.Text)));

            var ink = PortableRenderingTests.ReadPaintedSourceLabels(page, columns);
            bool stacksRight = orientation is "vert270" or "mongolianVert";
            double step = stacksRight ? 21.6 : -21.6;
            for (int i = 0; i < columns.Length; ++i)
            {
                TestAssert.True(Math.Abs(ink[i][0].Origin.X - ink[0][0].Origin.X - i * step) < .02,
                    "Each visible column uses the measured stacking order and pitch.");
                double inkTop = ink[i].Max(glyph => glyph.Ink.Y + glyph.Ink.Height);
                double inkBottom = ink[i].Min(glyph => glyph.Ink.Y);
                TestAssert.True(inkBottom >= page.Height - 262.1 && inkTop <= page.Height - 148.9,
                    $"The {orientation} ink for {columns[i]} stays in the flow interval with allowance for the pinned font's overhang. Observed {inkBottom:F3}..{inkTop:F3}.");
            }
        }

        PdfPage narrow = RenderVerticalTextProbe("mongolianVert", flowWidth, 107 * 12_700, noInsets, VerticalProbeRun(label));
        TestAssert.Equal("Alpha |Bravo |Charlie |Delta Echo |Foxtrot Golf |Hotel India |Juliet Kilo |Lima",
            string.Join('|', DocxCommentsTests.ReadEmbeddedGlyphTextShows(narrow).Select(show => show.Text)));

        const string inactiveBody = """
            <p:extLst><p:ext uri="{4B9D36D6-8C04-467B-89C8-C746190D11AC}">
              <probe:metadata xmlns:probe="urn:ooxpdf:qualification:inert"><a:bodyPr vert="mongolianVert"/></probe:metadata>
            </p:ext></p:extLst>
            """;
        string linkedRuns = VerticalProbeRun(string.Concat(columns[..^1])) + VerticalProbeRun(columns[^1], link: true);
        PdfPage upward = RenderVerticalTextProbe("vert270", flowWidth, fontBoundHeight, noInsets, linkedRuns);
        PdfPage upwardWithMetadata = RenderVerticalTextProbe("vert270", flowWidth, fontBoundHeight, noInsets,
            linkedRuns, shapeExtensions: inactiveBody);
        TestAssert.Equal(upward.Content, upwardWithMetadata.Content);
        TestAssert.Equal(VerticalProbeUri, upward.Annotations.Single().Uri);
        TestAssert.Equal(upward.Annotations.Single(), upwardWithMetadata.Annotations.Single());

        PdfPage linked = RenderVerticalTextProbe("mongolianVert", flowWidth, fontBoundHeight, noInsets, linkedRuns);
        TestAssert.Equal(string.Join('|', columns), string.Join('|', DocxCommentsTests.ReadEmbeddedGlyphTextShows(linked).Select(show => show.Text)));
        var link = linked.Annotations.Single();
        TestAssert.Equal(VerticalProbeUri, link.Uri);
        var last = PortableRenderingTests.ReadPaintedSourceLabel(linked, columns[^1]);
        TestAssert.True(last.All(glyph => glyph.Origin.X >= link.X - .02 && glyph.Origin.X <= link.X + link.Width + .02 &&
            glyph.Origin.Y >= link.Y - .02 && glyph.Origin.Y <= link.Y + link.Height + .02) &&
            link.X >= 12 + 6 * 21.6 - 1 && link.X + link.Width <= 12 + 7 * 21.6 + 1,
            "The last linked source run follows its painted column instead of the legacy per-word lane.");
    }

    private const string VerticalProbeUri = "https://example.invalid/stacked";

    private static PdfPage RenderVerticalTextProbe(string orientation, bool insets = false, bool split = false, bool link = false)
    {
        const string label = "Wxyz";
        string runs = split ? VerticalProbeRun(label[..2]) + VerticalProbeRun(label[2..], link) : VerticalProbeRun(label, link);
        string insetAttributes = insets ? """lIns="165100" tIns="254000" rIns="38100" bIns="63500" """ :
            """lIns="0" tIns="0" rIns="0" bIns="0" """;
        return RenderVerticalTextProbe(orientation, insets ? 2540000 : 1905000, insets ? 2540000 : 3302000, insetAttributes, runs);
    }

    private static PdfPage RenderVerticalTextProbe(string orientation, int width, int height, string bodyAttributes,
        string runs, int x = 152400, string? additionalParagraphs = null, string? shapeExtensions = null,
        Func<string, string>? composeShapes = null, string? warpPreset = null)
    {
        string bodySuffix = warpPreset is null ? "/>" : $"""><a:prstTxWarp prst="{warpPreset}"/></a:bodyPr>""";
        string shape = $$"""
            <p:sp>
              <p:spPr>
                <a:xfrm><a:off x="{{x}}" y="1905000"/><a:ext cx="{{width}}" cy="{{height}}"/></a:xfrm>
                <a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln>
              </p:spPr>
              <p:txBody>
                <a:bodyPr vert="{{orientation}}" anchor="t" {{bodyAttributes}}{{bodySuffix}}
                <a:lstStyle/>{{VerticalProbeParagraph(runs)}}{{additionalParagraphs}}
              </p:txBody>{{shapeExtensions}}
            </p:sp>
            """;
        using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/_rels/slide1.xml.rels"] = $"""
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="paintedLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{VerticalProbeUri}" TargetMode="External"/>
                </Relationships>
                """,
            ["ppt/slides/slide1.xml"] = $$"""
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree>{{composeShapes?.Invoke(shape) ?? shape}}</p:spTree></p:cSld>
                </p:sld>
                """
        });
        using var package = OoxPackage.Open(input, default);
        var document = new PptxReader().Read(package, default);
        return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
            .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
    }

    private static string VerticalProbeParagraph(string runs) =>
        $"""<a:p><a:pPr marL="0" indent="0" algn="l"/>{runs}</a:p>""";

    private static string VerticalProbeRun(string text, bool link = false, int size = 1800) => $$"""
        <a:r><a:rPr sz="{{size}}" kern="0"><a:latin typeface="Arial"/>{{(link ? """<a:hlinkClick r:id="paintedLink"/>""" : "")}}</a:rPr><a:t>{{text}}</a:t></a:r>
        """;

    public static void PptxSyntheticTextOrientationVariantsProduceTransforms()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree>
                    <p:sp><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="914400" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr><p:txBody><a:bodyPr vert="vert" lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>VERT</a:t></a:r></a:p></p:txBody></p:sp>
                    <p:sp><p:spPr><a:xfrm><a:off x="2286000" y="914400"/><a:ext cx="914400" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr><p:txBody><a:bodyPr vert="vert270" lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>V270</a:t></a:r></a:p></p:txBody></p:sp>
                    <p:sp><p:spPr><a:xfrm><a:off x="3657600" y="914400"/><a:ext cx="914400" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr><p:txBody><a:bodyPr vert="eaVert" lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>EAV</a:t></a:r></a:p></p:txBody></p:sp>
                    <p:sp><p:spPr><a:xfrm><a:off x="5029200" y="914400"/><a:ext cx="914400" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr><p:txBody><a:bodyPr vert="wordArtVert" lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>WAV</a:t></a:r></a:p></p:txBody></p:sp>
                    <p:sp><p:spPr><a:xfrm><a:off x="6400800" y="914400"/><a:ext cx="914400" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr><p:txBody><a:bodyPr vert="wordArtVertRtl" lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>WAR</a:t></a:r></a:p></p:txBody></p:sp>
                    <p:sp><p:spPr><a:xfrm><a:off x="7772400" y="914400"/><a:ext cx="914400" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr><p:txBody><a:bodyPr vert="mongolianVert" lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>MON</a:t></a:r></a:p></p:txBody></p:sp>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0 -1 1 0", pdf);
        TestAssert.Contains("-0 1 -1 -0", pdf);
        TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_TEXT_ORIENTATION"), "Known text orientation variants should be routed through the orientation model.");
    }

    public static void PptxSyntheticTextBoxEmbedsFontAndDrawsGlyphs()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld>
                    <p:spTree>
                      <p:sp>
                        <p:spPr>
                          <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm>
                          <a:prstGeom prst="rect"/>
                        </p:spPr>
                        <p:txBody>
                          <a:bodyPr/>
                          <a:lstStyle/>
                          <a:p>
                            <a:r>
                              <a:rPr sz="2400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr>
                              <a:t>Hello</a:t>
                            </a:r>
                          </a:p>
                        </p:txBody>
                      </p:sp>
                    </p:spTree>
                  </p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/Subtype /Type0", pdf);
        TestAssert.Contains("/ToUnicode", pdf);
        TestAssert.Contains("BT", pdf);
        TestAssert.Contains("/F1 24 Tf", pdf);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.Contains(" TJ", pdf);
    }

    // Office merges adjacent same-style source runs into one text operation;
    // the whitespace-controls visual probe pins 13 Office ops where the old
    // boundary rule emitted 15. Same-style runs merge; hyperlink, math/autofit,
    // alignment, and PreventCoalesce guards are unchanged.
    public static void PptxSyntheticTextBoxMergesSameStyleEmphasisSourceRuns()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld>
                    <p:spTree>
                      <p:sp>
                        <p:spPr>
                          <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm>
                          <a:prstGeom prst="rect"/>
                        </p:spPr>
                        <p:txBody>
                          <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/>
                          <a:lstStyle/>
                          <a:p>
                            <a:r><a:rPr sz="1800" b="1"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha</a:t></a:r>
                            <a:r><a:rPr sz="1800" b="1"><a:latin typeface="Arial"/></a:rPr><a:t>Beta</a:t></a:r>
                            <a:r><a:rPr sz="1800" b="1"><a:latin typeface="Arial"/></a:rPr><a:t>Gamma</a:t></a:r>
                          </a:p>
                        </p:txBody>
                      </p:sp>
                    </p:spTree>
                  </p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Equal(1, pdf.AsSpan().Count(" TJ"));
    }

    public static void PptxSyntheticTextBoxPreservesFractionalFontSize()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld>
                    <p:spTree>
                      <p:sp>
                        <p:spPr>
                          <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm>
                          <a:prstGeom prst="rect"/>
                        </p:spPr>
                        <p:txBody>
                          <a:bodyPr/>
                          <a:lstStyle/>
                          <a:p>
                            <a:r>
                              <a:rPr sz="996"><a:latin typeface="Arial"/></a:rPr>
                              <a:t>Fractional</a:t>
                            </a:r>
                          </a:p>
                        </p:txBody>
                      </p:sp>
                    </p:spTree>
                  </p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/F1 9.96 Tf", pdf);

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        PptxTextFrameModelSnapshot frame = PptxRenderer.InspectTextFrameModels(document, package, 0).Single();
        TestAssert.Equal(9.96d, frame.Paragraphs[0].Runs[0].FontSize);

        PptxTextFrameLayoutSnapshot layoutFrame = PptxRenderer.InspectTextLayout(document, package, 0).Frames.Single();
        TestAssert.Equal(9.96d, layoutFrame.Paragraphs[0].Lines[0].Spans[0].FontSize);
    }

    public static void PptxSyntheticTextBoxClipIntersectsSlideBounds()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld>
                    <p:spTree>
                      <p:sp>
                        <p:spPr>
                          <a:xfrm><a:off x="914400" y="-45720"/><a:ext cx="914400" cy="274320"/></a:xfrm>
                          <a:prstGeom prst="rect"/>
                        </p:spPr>
                        <p:txBody>
                          <a:bodyPr vertOverflow="clip" lIns="0" tIns="0" rIns="0" bIns="0"/>
                          <a:lstStyle/>
                          <a:p>
                            <a:r>
                              <a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr>
                              <a:t>Clip</a:t>
                            </a:r>
                          </a:p>
                        </p:txBody>
                      </p:sp>
                    </p:spTree>
                  </p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("72 522 72 18 re W* n", pdf);
        TestAssert.DoesNotContain("72 522 72 21.6 re W* n", pdf);
    }

    public static void PptxSyntheticRoundRectUsesPresetTextRectangle()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld>
                    <p:spTree>
                      <p:sp>
                        <p:nvSpPr><p:cNvPr id="2" name="RectTextBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                        <p:spPr>
                          <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="1371600"/></a:xfrm>
                          <a:prstGeom prst="rect"/>
                        </p:spPr>
                        <p:txBody>
                          <a:bodyPr/>
                          <a:lstStyle/>
                          <a:p><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>RECT</a:t></a:r></a:p>
                        </p:txBody>
                      </p:sp>
                      <p:sp>
                        <p:nvSpPr><p:cNvPr id="3" name="RoundRectTextBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                        <p:spPr>
                          <a:xfrm><a:off x="3657600" y="914400"/><a:ext cx="1828800" cy="1371600"/></a:xfrm>
                          <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
                        </p:spPr>
                        <p:txBody>
                          <a:bodyPr/>
                          <a:lstStyle/>
                          <a:p><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>ROUND</a:t></a:r></a:p>
                        </p:txBody>
                      </p:sp>
                    </p:spTree>
                  </p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        IReadOnlyList<PptxTextFrameModelSnapshot> frames = PptxRenderer.InspectTextFrameModels(document, package, 0);

        PptxTextFrameModelSnapshot rect = frames.Single(frame => frame.Paragraphs[0].Runs[0].Text == "RECT");
        PptxTextFrameModelSnapshot round = frames.Single(frame => frame.Paragraphs[0].Runs[0].Text == "ROUND");
        double roundInset = (108d * 16667d / 100000d) * (1d - Math.Sqrt(0.5d));
        TestAssert.Equal(79.2d, rect.TextX);
        TestAssert.Equal(Math.Round(288d + 7.2d + roundInset, 6), Math.Round(round.TextX, 6));
        TestAssert.Equal(Math.Round(144d - 14.4d - (2d * roundInset), 6), Math.Round(round.TextWidth, 6));
    }

    public static void PptxSyntheticTextBoxAppliesOfficePdfFontSizeGridOnlyAtEmission()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld>
                    <p:spTree>
                      <p:sp>
                        <p:spPr>
                          <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm>
                          <a:prstGeom prst="rect"/>
                        </p:spPr>
                        <p:txBody>
                          <a:bodyPr><a:noAutofit/></a:bodyPr>
                          <a:lstStyle/>
                          <a:p>
                            <a:r>
                              <a:rPr sz="1000"><a:latin typeface="Arial"/></a:rPr>
                              <a:t>Office grid</a:t>
                            </a:r>
                          </a:p>
                        </p:txBody>
                      </p:sp>
                    </p:spTree>
                  </p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/F1 9.96 Tf", pdf);

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        PptxTextFrameModelSnapshot frame = PptxRenderer.InspectTextFrameModels(document, package, 0).Single();
        TestAssert.Equal(10d, frame.Paragraphs[0].Runs[0].FontSize);

        PptxTextFrameLayoutSnapshot layoutFrame = PptxRenderer.InspectTextLayout(document, package, 0).Frames.Single();
        TestAssert.Equal(10d, layoutFrame.Paragraphs[0].Lines[0].Spans[0].FontSize);

        PptxTextGlyphRunSnapshot glyphRun = PptxRenderer.InspectTextGlyphRuns(document, package, 0).Single();
        TestAssert.Equal(0, glyphRun.FrameIndex);
        TestAssert.Equal(0, glyphRun.ParagraphIndex);
        TestAssert.Equal(0, glyphRun.LineIndex);
        TestAssert.Equal(frame.FontScale, glyphRun.FrameFontScale);
        TestAssert.Equal(72d, glyphRun.FrameShapeX);
        TestAssert.Equal(72d, glyphRun.FrameShapeTopY);
        TestAssert.Equal("Square", glyphRun.FrameWrapMode);
        TestAssert.Equal("noAutofit", glyphRun.FrameAutofitMode);
        TestAssert.Equal(frame.TextX, glyphRun.FrameTextX);
        TestAssert.Equal(frame.TextWidth, glyphRun.FrameTextWidth);
        TestAssert.Equal(1, glyphRun.FrameColumnCount);
        TestAssert.Equal(0d, glyphRun.FrameColumnSpacing);
        TestAssert.Equal(10d, glyphRun.LineMaxFontSize);
        TestAssert.Equal(10d, glyphRun.LayoutFontSize);
        TestAssert.Equal(9.96d, glyphRun.PdfFontSize);
    }

    public static void PptxSyntheticTextBoxAppliesOfficePdfFontSizeGridAcrossSizes()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld>
                    <p:spTree>
                      <p:sp>
                        <p:spPr>
                          <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="5486400"/></a:xfrm>
                          <a:prstGeom prst="rect"/>
                        </p:spPr>
                        <p:txBody>
                          <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" wrap="none"><a:noAutofit/></a:bodyPr>
                          <a:lstStyle/>
                          <a:p><a:r><a:rPr sz="700"><a:latin typeface="Arial"/></a:rPr><a:t>Size7</a:t></a:r></a:p>
                          <a:p><a:r><a:rPr sz="800"><a:latin typeface="Arial"/></a:rPr><a:t>Size8</a:t></a:r></a:p>
                          <a:p><a:r><a:rPr sz="900"><a:latin typeface="Arial"/></a:rPr><a:t>Size9</a:t></a:r></a:p>
                          <a:p><a:r><a:rPr sz="1000"><a:latin typeface="Arial"/></a:rPr><a:t>Size10</a:t></a:r></a:p>
                          <a:p><a:r><a:rPr sz="1300"><a:latin typeface="Arial"/></a:rPr><a:t>Size13</a:t></a:r></a:p>
                          <a:p><a:r><a:rPr sz="1400"><a:latin typeface="Arial"/></a:rPr><a:t>Size14</a:t></a:r></a:p>
                          <a:p><a:r><a:rPr sz="1600"><a:latin typeface="Arial"/></a:rPr><a:t>Size16</a:t></a:r></a:p>
                          <a:p><a:r><a:rPr sz="1900"><a:latin typeface="Arial"/></a:rPr><a:t>Size19</a:t></a:r></a:p>
                          <a:p><a:r><a:rPr sz="2000"><a:latin typeface="Arial"/></a:rPr><a:t>Size20</a:t></a:r></a:p>
                          <a:p><a:r><a:rPr sz="3000"><a:latin typeface="Arial"/></a:rPr><a:t>Size30</a:t></a:r></a:p>
                        </p:txBody>
                      </p:sp>
                    </p:spTree>
                  </p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        Dictionary<double, double> grid = PptxRenderer.InspectTextGlyphRuns(document, package, 0)
            .ToDictionary(run => run.LayoutFontSize, run => run.PdfFontSize);

        TestAssert.Equal(6.96d, grid[7d]);
        TestAssert.Equal(8.04d, grid[8d]);
        TestAssert.Equal(9d, grid[9d]);
        TestAssert.Equal(9.96d, grid[10d]);
        TestAssert.Equal(12.96d, grid[13d]);
        TestAssert.Equal(14.04d, grid[14d]);
        TestAssert.Equal(15.96d, grid[16d]);
        TestAssert.Equal(18.96d, grid[19d]);
        TestAssert.Equal(20.04d, grid[20d]);
        TestAssert.Equal(30d, grid[30d]);
    }

    public static void PptxSyntheticTextBoxHonorsNoFillText()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p>
                        <a:r><a:rPr sz="2400"><a:noFill/></a:rPr><a:t>Hidden</a:t></a:r>
                        <a:r><a:rPr sz="2400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t> visible</a:t></a:r>
                      </a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/GS0F100000S gs", pdf);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.Contains(" TJ", pdf);
    }

    public static void PptxSyntheticTextBoxRendersTextOutline()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p>
                        <a:r>
                          <a:rPr sz="2400">
                            <a:noFill/>
                            <a:ln w="12700"><a:solidFill><a:srgbClr val="00AA00"/></a:solidFill></a:ln>
                            <a:latin typeface="Arial"/>
                          </a:rPr>
                          <a:t>Outline</a:t>
                        </a:r>
                      </a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0 0.667 0 RG", pdf);
        TestAssert.Contains("1 Tr", pdf);
        TestAssert.Contains("0 Tr", pdf);
        TestAssert.Contains(" TJ", pdf);
        TestAssert.DoesNotContain(" c\r\nS", pdf);
        TestAssert.DoesNotContain(" h\r\nS", pdf);
    }

    public static void PptxSyntheticGradientTextFillEmitsDiagnosticUntilTextGradientExists()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="2400">
                        <a:gradFill><a:gsLst>
                          <a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>
                          <a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs>
                        </a:gsLst><a:lin ang="0"/></a:gradFill>
                        <a:latin typeface="Arial"/>
                      </a:rPr><a:t>Gradient text</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        PptxTextRunModelSnapshot run = PptxRenderer.InspectTextFrameModels(document, package, 0)
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Runs)
            .Single(textRun => textRun.Text == "Gradient text");
        TestAssert.Equal("FallbackBlack", run.ColorSource);
        TestAssert.True(diagnostics.Any(d => d.Id == "PPTX_UNSUPPORTED_GRADIENT_FILL"), "Gradient text fill should remain diagnostic-covered until text gradients are rendered structurally.");
    }

    public static void PptxSyntheticTextBoxResolvesDrawingMlColorForms()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p>
                        <a:r><a:rPr sz="2400"><a:solidFill><a:prstClr val="orange"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Preset</a:t></a:r>
                        <a:br/>
                        <a:r><a:rPr sz="2400"><a:solidFill><a:sysClr val="windowText" lastClr="112233"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>System</a:t></a:r>
                        <a:br/>
                        <a:r><a:rPr sz="2400"><a:solidFill><a:scrgbClr r="50000" g="25000" b="0"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>ScRgb</a:t></a:r>
                        <a:br/>
                        <a:r><a:rPr sz="2400"><a:solidFill><a:hslClr hue="7200000" sat="100000" lum="50000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Hsl</a:t></a:r>
                      </a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0.647 0 rg", pdf);
        TestAssert.Contains("0.067 0.133 0.2 rg", pdf);
        TestAssert.Contains("0.737 0.537 0 rg", pdf);
        TestAssert.Contains("0 1 0 rg", pdf);
    }

    public static void PptxSyntheticTextBoxHonorsBodyInsets()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="914400" rIns="0" tIns="914400" bIns="0"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"/><a:t>Inset</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("<< /Type /Pages /Count 1 /Kids [3 0 R] >>", pdf);
        TestAssert.Contains("/MediaBox [0 0 720 540]", pdf);
        TestAssert.True(pdf.Contains(" TJ", StringComparison.Ordinal) || pdf.Contains("> Tj", StringComparison.Ordinal), "Expected inset body text to be drawn as PDF text.");
    }

    public static void PptxTextModelExposesTypedBodyProperties()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr vert="vert270" anchor="b" anchorCtr="1" wrap="none" vertOverflow="ellipsis" numCol="3" spcCol="914400" lIns="182880" rIns="0" tIns="457200" bIns="0" compatLnSpc="1" rot="5400000">
                        <a:normAutofit fontScale="80000" lnSpcReduction="12000"/>
                      </a:bodyPr>
                      <a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"/><a:t>Body properties</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextFrameModelSnapshot frame = PptxRenderer.InspectTextFrameModels(document, package, 0).Single();
        TestAssert.Equal(14.4d, frame.InsetLeft);
        TestAssert.Equal(0d, frame.InsetRight);
        TestAssert.Equal(36d, frame.InsetTop);
        TestAssert.Equal(0d, frame.InsetBottom);
        TestAssert.Equal("182880", frame.InsetLeftValue ?? string.Empty);
        TestAssert.Equal("0", frame.InsetRightValue ?? string.Empty);
        TestAssert.Equal("457200", frame.InsetTopValue ?? string.Empty);
        TestAssert.Equal("0", frame.InsetBottomValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.InsetLeftSource);
        TestAssert.Equal("DirectBodyPr", frame.InsetRightSource);
        TestAssert.Equal("DirectBodyPr", frame.InsetTopSource);
        TestAssert.Equal("DirectBodyPr", frame.InsetBottomSource);
        TestAssert.Equal("Vertical270", frame.Orientation);
        TestAssert.Equal("vert270", frame.OrientationValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.OrientationSource);
        TestAssert.Equal("Bottom", frame.VerticalAnchor);
        TestAssert.Equal("b", frame.VerticalAnchorValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.VerticalAnchorSource);
        TestAssert.Equal(true, frame.AnchorCenter);
        TestAssert.Equal("1", frame.AnchorCenterValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.AnchorCenterSource);
        TestAssert.Equal("None", frame.WrapMode);
        TestAssert.Equal("none", frame.WrapValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.WrapSource);
        TestAssert.Equal("Ellipsis", frame.VerticalOverflow);
        TestAssert.Equal("ellipsis", frame.VerticalOverflowValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.VerticalOverflowSource);
        TestAssert.Equal(3, frame.ColumnCount);
        TestAssert.Equal(72d, frame.ColumnSpacing);
        TestAssert.Equal("DirectBodyPr", frame.ColumnSource);
        TestAssert.Equal("DirectBodyPr", frame.ColumnCountSource);
        TestAssert.Equal("DirectBodyPr", frame.ColumnSpacingSource);
        TestAssert.Equal("3", frame.ColumnCountValue ?? string.Empty);
        TestAssert.Equal("914400", frame.ColumnSpacingValue ?? string.Empty);
        TestAssert.Equal("normAutofit", frame.AutofitModeValue);
        TestAssert.Equal("DirectBodyPr", frame.AutofitModeSource);
        TestAssert.Equal(0.8d, frame.FontScale);
        TestAssert.Equal("80000", frame.FontScaleValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.FontScaleSource);
        TestAssert.Equal(0.88d, frame.LineSpacingScale);
        TestAssert.Equal("12000", frame.LineSpacingReductionValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.LineSpacingScaleSource);
        TestAssert.Equal(true, frame.CompatibleLineSpacing);
        TestAssert.Equal("1", frame.CompatibleLineSpacingValue);
        TestAssert.Equal("DirectBodyPr", frame.CompatibleLineSpacingSource);
        TestAssert.Equal(90d, frame.RotationDegrees ?? double.NaN);
        TestAssert.Equal("5400000", frame.RotationValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.RotationDegreesSource);
    }

    public static void PptxTextModelKeepsUnknownBodyPropertyEnumsObservable()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr vert="futureVert" anchor="futureAnchor" anchorCtr="futureAnchorCenter" wrap="futureWrap" vertOverflow="futureOverflow"/>
                      <a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"/><a:t>Unknown body properties</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextFrameModelSnapshot frame = PptxRenderer.InspectTextFrameModels(document, package, 0).Single();
        TestAssert.Equal("Unknown", frame.Orientation);
        TestAssert.Equal("futureVert", frame.OrientationValue ?? string.Empty);
        TestAssert.Equal("Unknown", frame.VerticalAnchor);
        TestAssert.Equal("futureAnchor", frame.VerticalAnchorValue ?? string.Empty);
        TestAssert.Equal(false, frame.AnchorCenter);
        TestAssert.Equal("futureAnchorCenter", frame.AnchorCenterValue ?? string.Empty);
        TestAssert.Equal("Unknown", frame.WrapMode);
        TestAssert.Equal("futureWrap", frame.WrapValue ?? string.Empty);
        TestAssert.Equal("Unknown", frame.VerticalOverflow);
        TestAssert.Equal("futureOverflow", frame.VerticalOverflowValue ?? string.Empty);
    }

    public static void PptxTextModelPreservesInvalidNumericBodyPropertyTokens()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr numCol="futureColumns" spcCol="futureSpacing" lIns="futureLeft" rIns="futureRight" tIns="futureTop" bIns="futureBottom" rot="futureRotation">
                        <a:normAutofit fontScale="futureScale" lnSpcReduction="futureReduction"/>
                      </a:bodyPr>
                      <a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"/><a:t>Invalid numeric body properties</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextFrameModelSnapshot frame = PptxRenderer.InspectTextFrameModels(document, package, 0).Single();
        TestAssert.Equal(7.2d, frame.InsetLeft);
        TestAssert.Equal(7.2d, frame.InsetRight);
        TestAssert.Equal(3.6d, frame.InsetTop);
        TestAssert.Equal(3.6d, frame.InsetBottom);
        TestAssert.Equal("futureLeft", frame.InsetLeftValue ?? string.Empty);
        TestAssert.Equal("futureRight", frame.InsetRightValue ?? string.Empty);
        TestAssert.Equal("futureTop", frame.InsetTopValue ?? string.Empty);
        TestAssert.Equal("futureBottom", frame.InsetBottomValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.InsetLeftSource);
        TestAssert.Equal(1, frame.ColumnCount);
        TestAssert.Equal(0d, frame.ColumnSpacing);
        TestAssert.Equal("futureColumns", frame.ColumnCountValue ?? string.Empty);
        TestAssert.Equal("futureSpacing", frame.ColumnSpacingValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.ColumnCountSource);
        TestAssert.Equal("DirectBodyPr", frame.ColumnSpacingSource);
        TestAssert.Equal(1d, frame.FontScale);
        TestAssert.Equal("futureScale", frame.FontScaleValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.FontScaleSource);
        TestAssert.Equal(1d, frame.LineSpacingScale);
        TestAssert.Equal("futureReduction", frame.LineSpacingReductionValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.LineSpacingScaleSource);
        TestAssert.Equal(null, frame.RotationDegrees);
        TestAssert.Equal("futureRotation", frame.RotationValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.RotationDegreesSource);
    }

    public static void PptxTextModelDirectTopAnchorOverridesInheritedBottomAnchor()
    {
        PptxTextFrameModelSnapshot frame = PptxTests.InspectPlaceholderBodyProperties(
            layoutXml: """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:nvSpPr><p:cNvPr id="2" name="Layout Body"/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
                    <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody><a:bodyPr anchor="b"><a:normAutofit fontScale="80000"/></a:bodyPr><a:lstStyle/><a:p/></p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sldLayout>
                """,
            slideXml: """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:nvSpPr><p:cNvPr id="3" name="Slide Body"/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
                    <p:txBody><a:bodyPr anchor="t"/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"/><a:t>Direct top anchor</a:t></a:r></a:p></p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """);

        TestAssert.Equal("Top", frame.VerticalAnchor);
        TestAssert.Equal("t", frame.VerticalAnchorValue ?? string.Empty);
        TestAssert.Equal("DirectBodyPr", frame.VerticalAnchorSource);
        TestAssert.Equal(0d, frame.VerticalOffset);
    }

    public static void PptxTextModelPreservesRunStyleTokens()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p>
                        <a:pPr><a:defRPr u="dbl" strike="dblStrike" cap="small"/></a:pPr>
                        <a:r><a:rPr sz="1800" u="futureUnderline" strike="futureStrike" cap="futureCaps"/><a:t>Unknown</a:t></a:r>
                        <a:r><a:rPr sz="1800" u="none" strike="noStrike" cap="all"/><a:t>Off</a:t></a:r>
                        <a:r><a:rPr sz="1800"/><a:t>Default</a:t></a:r>
                      </a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextRunModelSnapshot[] runs = PptxRenderer.InspectTextFrameModels(document, package, 0)
            .Single()
            .Paragraphs.Single()
            .Runs.ToArray();
        TestAssert.Equal("futureUnderline", runs[0].UnderlineValue ?? string.Empty);
        TestAssert.True(runs[0].Underline, "Expected unknown underline tokens to remain enabled until an Office-aligned renderer handles them.");
        TestAssert.Equal("futureStrike", runs[0].StrikeValue ?? string.Empty);
        TestAssert.True(runs[0].Strike, "Expected unknown strike tokens to remain enabled until an Office-aligned renderer handles them.");
        TestAssert.Equal("futureCaps", runs[0].CapsValue ?? string.Empty);
        TestAssert.Equal("none", runs[1].UnderlineValue ?? string.Empty);
        TestAssert.True(!runs[1].Underline, "Expected explicit underline none to remain disabled.");
        TestAssert.Equal("noStrike", runs[1].StrikeValue ?? string.Empty);
        TestAssert.True(!runs[1].Strike, "Expected explicit noStrike to remain disabled.");
        TestAssert.Equal("all", runs[1].CapsValue ?? string.Empty);
        TestAssert.Equal("dbl", runs[2].UnderlineValue ?? string.Empty);
        TestAssert.Equal("dblStrike", runs[2].StrikeValue ?? string.Empty);
        TestAssert.Equal("small", runs[2].CapsValue ?? string.Empty);
    }

    public static void PptxSyntheticTextBoxHonorsLineBreaks()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"/><a:t>First</a:t></a:r><a:br/><a:r><a:rPr sz="1800"/><a:t>Second</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 1 79.2 447.581 Tm", pdf);
        TestAssert.Contains("1 0 0 1 79.2 425.261 Tm", pdf);
    }

    public static void PptxSyntheticTextRunLineFeedForcesManualBreak()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1200"><a:latin typeface="Cambria"/></a:rPr><a:t>Alpha&#xA;Beta Gamma</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextFrameModelSnapshot frame = PptxRenderer.InspectTextFrameModels(document, package, 0).Single();
        TestAssert.True(frame.Paragraphs[0].HasManualLineBreak, "Expected literal line-feed text to preserve manual line-break state.");

        PptxTextFlowSegmentSnapshot[] segments = PptxRenderer.InspectTextFlow(document, package, 0)
            .Frames.Single()
            .Paragraphs.Single()
            .Runs.Single()
            .Segments.ToArray();
        TestAssert.Equal("Break", segments[1].Kind);

        string[] renderedLines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames.Single()
            .Paragraphs.Single()
            .Lines
            .Select(line => string.Concat(line.Spans.Select(span => span.Text)))
            .ToArray();
        TestAssert.Equal(2, renderedLines.Length);
        TestAssert.Equal("Alpha", renderedLines[0]);
        TestAssert.Equal("Beta Gamma", renderedLines[1]);
    }

    public static void PptxSyntheticTextBoxLineBreaksUseExplicitLineSpacing()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:pPr><a:lnSpc><a:spcPts val="2400"/></a:lnSpc></a:pPr><a:r><a:rPr sz="1800"/><a:t>First</a:t></a:r><a:br/><a:r><a:rPr sz="1800"/><a:t>Second</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextFrameModelSnapshot frame = PptxRenderer.InspectTextFrameModels(document, package, 0).Single();
        TestAssert.True(frame.Paragraphs[0].HasVisibleContent, "Expected the text model to preserve paragraph-visible-content state.");
        TestAssert.True(frame.Paragraphs[0].HasManualLineBreak, "Expected the text model to preserve manual line-break state.");
        TestAssert.True(Math.Abs(frame.Paragraphs[0].FirstLineFallbackFontSize - 18d) < 0.01d, "Expected the text model to preserve the first-line fallback font size.");

        PptxTextLayoutSnapshot layout = PptxRenderer.InspectTextLayout(document, package, 0);
        PptxTextLineLayoutSnapshot[] lines = layout.Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        TestAssert.True(lines.All(line => line.LineSpacingKind == "Absolute"), "Expected manual-break lines to keep absolute spcPts line spacing.");
        TestAssert.True(lines.All(line => Math.Abs(line.Advance - 24d) < 0.01d), "Expected absolute spcPts line spacing to own a 24pt line box advance.");
        TestAssert.True(Math.Abs((lines[0].BaselineY - lines[1].BaselineY) - 24d) < 0.01d, "Expected manual line break baselines to step by the absolute line spacing.");
    }

    public static void PptxSyntheticTextCompressedExplicitLineSpacingMovesBaselineByLineBoxReduction()
    {
        string input = TestFixtures.PublicCasePath("pptx-ladder-04-typography-section-baseline-probe.pptx");

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        IReadOnlyList<PptxTextParagraphLayoutSnapshot> paragraphs = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames.Single().Paragraphs;
        TestAssert.True(paragraphs.SelectMany(paragraph => paragraph.Lines).All(line => line.LineSpacingKind == "Multiple"),
            "Expected the section baseline probe to keep explicit percentage line spacing.");

        const double officeBaselineFallback = 0.974d;
        const double normalLineHeight = 1.2d;
        const double lineSpacingCompression = 0.10d;

        CheckParagraph("Office PDF", 66d);
        CheckParagraph("Large text boxes reveal first-baseline placement.", 36d);
        CheckParagraph("Public synthetic text avoids private document content.", 24d);

        void CheckParagraph(string sourceText, double fontSize)
        {
            // A substitute font can wrap an earlier paragraph onto another line.
            // Look up the authored run and verify every line of its paragraph.
            IReadOnlyList<PptxTextLineLayoutSnapshot> lines = paragraphs
                .Single(paragraph => paragraph.Lines.Any(line => line.Spans.Any(span => span.SourceText == sourceText)))
                .Lines;
            double expected = fontSize * (officeBaselineFallback - normalLineHeight * lineSpacingCompression);

            foreach (PptxTextLineLayoutSnapshot line in lines)
            {
                TestAssert.True(Math.Abs(line.MaxFontSize - fontSize) < 0.01d,
                    $"Expected {fontSize} pt text in the source paragraph \"{sourceText}\".");
                TestAssert.True(Math.Abs(line.BaselineOffset - expected) < 0.01d,
                    $"Expected the compressed baseline for \"{sourceText}\", got {line.BaselineOffset.ToString("0.###", CultureInfo.InvariantCulture)} pt.");
            }
        }
    }

    public static void PptxSyntheticTrailingBreakUsesEndParagraphFontSize()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="2743200"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"/><a:t>First</a:t></a:r><a:br/><a:endParaRPr sz="7200"/></a:p>
                      <a:p><a:r><a:rPr sz="1800"/><a:t>Next</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        double baselineGap = lines[0].BaselineY - lines[1].BaselineY;
        TestAssert.True(baselineGap > 100d, $"Expected 72pt endParaRPr trailing line to push the next paragraph down, got {baselineGap.ToString("0.###", CultureInfo.InvariantCulture)}pt.");
    }

    public static void PptxSyntheticEmptyParagraphUsesEndParagraphFontSize()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree>
                    <p:sp>
                      <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="2743200"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                      <p:txBody>
                        <a:bodyPr/><a:lstStyle/>
                        <a:p><a:endParaRPr sz="7200"/></a:p>
                        <a:p><a:r><a:rPr sz="1800"/><a:t>Next</a:t></a:r></a:p>
                      </p:txBody>
                    </p:sp>
                    <p:sp>
                      <p:spPr><a:xfrm><a:off x="4572000" y="914400"/><a:ext cx="2743200" cy="2743200"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                      <p:txBody>
                        <a:bodyPr/><a:lstStyle/>
                        <a:p><a:endParaRPr sz="1800"/></a:p>
                        <a:p><a:r><a:rPr sz="1800"/><a:t>Next</a:t></a:r></a:p>
                      </p:txBody>
                    </p:sp>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLayoutSnapshot layout = PptxRenderer.InspectTextLayout(document, package, 0);
        PptxTextFrameModelSnapshot[] models = PptxRenderer.InspectTextFrameModels(document, package, 0).ToArray();
        TestAssert.Equal(2, layout.Frames.Count);
        TestAssert.Equal(2, models.Count(model => model.Paragraphs.Any(paragraph => paragraph.HasEndParagraphProperties)));

        PptxTextLineLayoutSnapshot largeEndParagraphLine = layout.Frames[0]
            .Paragraphs
            .SelectMany(paragraph => paragraph.Lines)
            .Single();
        PptxTextLineLayoutSnapshot smallEndParagraphLine = layout.Frames[1]
            .Paragraphs
            .SelectMany(paragraph => paragraph.Lines)
            .Single();

        double baselineGap = smallEndParagraphLine.BaselineY - largeEndParagraphLine.BaselineY;
        TestAssert.True(baselineGap > 50d, $"Expected empty 72pt endParaRPr paragraph to advance more than the 18pt control, got {baselineGap.ToString("0.###", CultureInfo.InvariantCulture)}pt.");
    }

    public static void PptxSyntheticVerticalAnchorUsesEndParagraphFontSizeForEmptySpacing()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree>
                    <p:sp>
                      <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="3657600"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                      <p:txBody>
                        <a:bodyPr tIns="0" bIns="0" anchor="ctr"/><a:lstStyle/>
                        <a:p><a:r><a:rPr sz="1800"/><a:t>First</a:t></a:r></a:p>
                        <a:p><a:pPr><a:spcBef><a:spcPct val="100000"/></a:spcBef></a:pPr><a:endParaRPr sz="7200"/></a:p>
                        <a:p><a:r><a:rPr sz="1800"/><a:t>Next</a:t></a:r></a:p>
                      </p:txBody>
                    </p:sp>
                    <p:sp>
                      <p:spPr><a:xfrm><a:off x="4572000" y="914400"/><a:ext cx="2743200" cy="3657600"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                      <p:txBody>
                        <a:bodyPr tIns="0" bIns="0" anchor="ctr"/><a:lstStyle/>
                        <a:p><a:r><a:rPr sz="1800"/><a:t>First</a:t></a:r></a:p>
                        <a:p><a:pPr><a:spcBef><a:spcPts val="7200"/></a:spcBef></a:pPr><a:endParaRPr sz="7200"/></a:p>
                        <a:p><a:r><a:rPr sz="1800"/><a:t>Next</a:t></a:r></a:p>
                      </p:txBody>
                    </p:sp>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextFrameModelSnapshot[] models = PptxRenderer.InspectTextFrameModels(document, package, 0).ToArray();
        TestAssert.Equal(2, models.Length);
        TestAssert.True(models.All(model => model.Paragraphs[1].HasEndParagraphProperties), "Expected text model inspection to expose the empty endParaRPr owners.");
        TestAssert.True(models.All(model => model.Paragraphs[1].HasLayoutContent), "Expected endParaRPr-only paragraphs to be marked as layout content by the text model.");
        TestAssert.True(models.All(model => Math.Abs(model.Paragraphs[1].EndParagraphFontSize - 72d) < 0.001d), "Expected resolved end-paragraph font size to be owned by the text model before layout.");
        TestAssert.True(models.All(model => Math.Abs(model.Paragraphs[1].EmptySpacingBefore - 72d) < 0.001d), "Expected empty-paragraph spacing before to be resolved by the text model before layout.");
        TestAssert.True(models.All(model => Math.Abs(model.Paragraphs[1].EmptySpacingAfter) < 0.001d), "Expected absent empty-paragraph spacing after to be resolved by the text model before layout.");

        PptxTextLayoutSnapshot layout = PptxRenderer.InspectTextLayout(document, package, 0);
        TestAssert.Equal(2, layout.Frames.Count);

        PptxTextLineLayoutSnapshot[] percentSpacingLines = layout.Frames[0]
            .Paragraphs
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();
        PptxTextLineLayoutSnapshot[] pointSpacingLines = layout.Frames[1]
            .Paragraphs
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, percentSpacingLines.Length);
        TestAssert.Equal(2, pointSpacingLines.Length);
        TestAssert.True(Math.Abs(percentSpacingLines[0].BaselineY - pointSpacingLines[0].BaselineY) < 0.01d, "Expected percent and equivalent point spacing before an empty endParaRPr paragraph to estimate the same anchored text height.");
        TestAssert.True(Math.Abs(percentSpacingLines[1].BaselineY - pointSpacingLines[1].BaselineY) < 0.01d, "Expected anchored follow-up paragraph baselines to stay equivalent after empty endParaRPr spacing.");
    }

    public static void PptxSyntheticVerticalAnchorUsesLineAdvanceForVisibleLines()
    {

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="4572000"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>First</a:t></a:r></a:p>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Second</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextFrameModelSnapshot frame = PptxRenderer.InspectTextFrameModels(document, package, 0).Single();
        const double fontSize = 18d;
        double expectedOffset = (frame.TextHeight - 2d * fontSize * 1.2d) / 2d;

        TestAssert.Equal("Middle", frame.VerticalAnchor);
        TestAssert.True(Math.Abs(frame.VerticalOffset - expectedOffset) < 0.01d,
            $"Expected middle-anchor offset to use line advance (Office anchor-slack rule, anchor probe 2026-09-06); expected {expectedOffset.ToString("0.###", CultureInfo.InvariantCulture)}pt, got {frame.VerticalOffset.ToString("0.###", CultureInfo.InvariantCulture)}pt.");
    }

    public static void PptxSyntheticMiddleAnchorUsesSignedActualSlackWhenWrappedTextOverflows()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="365760"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha beta gamma delta epsilon zeta eta theta</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        // Pin advances so wrapping/anchoring assertions are independent of installed fonts.
        var fonts = new PresentationFontResolver(new TestFaceFontResolver());

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0, inspectionFonts: fonts)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.True(lines.Length > 1, "Expected narrow text to wrap before evaluating vertical anchoring.");
        TestAssert.True(Math.Abs(lines[0].TopY - 496.8d) < 0.01d,
            $"Expected overflowing middle-anchored text to use signed actual-layout slack instead of clamping to the frame top, got top Y {lines[0].TopY.ToString("0.###", CultureInfo.InvariantCulture)}pt.");
    }

    public static void PptxSyntheticTextWrapKeepsBreakSpaceAtLineEnd()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="650000" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr><a:noAutofit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha Beta</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        string firstLine = string.Concat(lines[0].Spans.Select(span => span.Text));
        string secondLine = string.Concat(lines[1].Spans.Select(span => span.Text));
        TestAssert.Equal("Alpha ", firstLine);
        TestAssert.Equal("Beta", secondLine);
    }

    public static void PptxParagraphRightMarginCombinesWithBodyInset()
    {
        (string Text, double X, double Y)[] Measure(int bodyInset, string paragraphMargin = "", string levelStyle = "")
        {
            string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
                ["_rels/.rels"] = PptxTests.PackageRelationship(),
                ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
                ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
                ["ppt/slides/slide1.xml"] = $$"""
                    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:cSld><p:spTree><p:sp>
                        <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1270000" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                        <p:txBody>
                          <a:bodyPr lIns="0" rIns="{{bodyInset}}" tIns="0" bIns="0"><a:noAutofit/></a:bodyPr>
                          <a:lstStyle>{{levelStyle}}</a:lstStyle>
                          <a:p><a:pPr algn="r" {{paragraphMargin}}/>
                            <a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha Bravo Delta Echo</a:t></a:r>
                          </a:p>
                        </p:txBody>
                      </p:sp></p:spTree></p:cSld>
                    </p:sld>
                    """
            });
            using FileStream stream = File.OpenRead(input);
            OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
            PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
            var fonts = new PresentationFontResolver(new TestFaceFontResolver());
            return PptxRenderer.InspectTextLayout(document, package, 0, inspectionFonts: fonts)
                .Frames.Single().Paragraphs.Single().Lines
                .Select(line => (string.Concat(line.Spans.Select(span => span.Text)), line.Spans[0].X, line.BaselineY))
                .ToArray();
        }

        const int twentyPoints = 254000;
        const int fiftyPoints = 635000;
        const string margin = "marR=\"381000\"";
        const string inherited = """<a:lvl1pPr marR="381000"/>""";
        var fullInset = Measure(fiftyPoints);
        var smallInset = Measure(twentyPoints);
        TestAssert.True(fullInset.Length > smallInset.Length, "The inset control must wrap additional lines.");
        TestAssert.True(fullInset.SequenceEqual(Measure(twentyPoints, margin)), "The right margin and inset share the line extent.");
        TestAssert.True(fullInset.SequenceEqual(Measure(twentyPoints, levelStyle: inherited)), "The level can supply the margin.");
        TestAssert.True(smallInset.SequenceEqual(Measure(twentyPoints, "marR=\"0\"", inherited)), "An explicit zero overrides the level.");
        TestAssert.True(smallInset.SequenceEqual(Measure(twentyPoints, "marR=\"invalid\"")), "An invalid margin keeps the default width.");
    }

    public static void PptxSyntheticLeadingManualBreakUsesBreakFontForAdvance()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="3657600"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1200"><a:latin typeface="Cambria Math"/></a:rPr><a:t>First line</a:t></a:r></a:p>
                      <a:p>
                        <a:pPr><a:defRPr sz="1800"><a:latin typeface="Cambria Math"/></a:defRPr></a:pPr>
                        <a:br><a:rPr sz="1100"><a:latin typeface="Cambria Math"/></a:rPr></a:br>
                        <a:r><a:rPr sz="1100"><a:latin typeface="Cambria Math"/></a:rPr><a:t>After break</a:t></a:r>
                      </a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        const double normalLineHeight = 1.2d;
        const double manualBreakLineHeight = 1.24d;
        double expectedTopGap = 12d * normalLineHeight + 11d * manualBreakLineHeight;
        double actualTopGap = lines[0].TopY - lines[1].TopY;
        TestAssert.True(Math.Abs(actualTopGap - expectedTopGap) < 0.01d,
            $"Expected a leading manual break to advance by the break run font size; expected {expectedTopGap.ToString("0.###", CultureInfo.InvariantCulture)}pt, got {actualTopGap.ToString("0.###", CultureInfo.InvariantCulture)}pt.");
    }

    public static void PptxSyntheticTextBeforeManualBreakKeepsNormalLineGrid()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="3657600"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/>
                      <a:p>
                        <a:r><a:rPr sz="1200"><a:latin typeface="Cambria Math"/></a:rPr><a:t>Before break</a:t></a:r>
                        <a:br><a:rPr sz="1200"><a:latin typeface="Cambria Math"/></a:rPr></a:br>
                        <a:r><a:rPr sz="1200"><a:latin typeface="Cambria Math"/></a:rPr><a:t>After break</a:t></a:r>
                      </a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        double expectedAdvance = 12d * 1.2d;
        TestAssert.True(Math.Abs((lines[0].TopY - lines[1].TopY) - expectedAdvance) < 0.01d,
            $"Expected a non-leading manual break to keep the normal line grid; expected {expectedAdvance.ToString("0.###", CultureInfo.InvariantCulture)}pt, got {(lines[0].TopY - lines[1].TopY).ToString("0.###", CultureInfo.InvariantCulture)}pt.");
        TestAssert.True(Math.Abs(lines[0].BaselineOffset - (12d * 0.9344d)) < 0.01d, "Expected the first line before a manual break to keep the manual-break baseline offset (Office fit-fixture: manual-break first baselines match the manual constant, not the floor).");
    }

    public static void PptxSyntheticTextWrapNoneKeepsLongTextOnOneLine()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="650000" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr wrap="none"><a:noAutofit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha Beta</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(1, lines.Length);
        TestAssert.Equal("Alpha Beta", string.Concat(lines[0].Spans.Select(span => span.Text)));
    }

    public static void PptxSyntheticTextBoxUsesCompatibleLineSpacing()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr compatLnSpc="1"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1200"/><a:t>First</a:t></a:r><a:br/><a:r><a:rPr sz="1200"/><a:t>Second</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        TestAssert.True(lines.All(line => line.LineSpacingKind == "Multiple"), "Expected compatLnSpc to keep a multiple line-spacing model.");
        TestAssert.True(lines.All(line => Math.Abs(line.Advance - 14.4d) < 0.01d), $"Expected non-autofit compatLnSpc to use Office's normal default line advance, got {string.Join(",", lines.Select(line => line.Advance.ToString("0.###", CultureInfo.InvariantCulture)))}.");
        TestAssert.True(Math.Abs((lines[0].BaselineY - lines[1].BaselineY) - 14.4d) < 0.01d, $"Expected compatible line spacing to keep normal default baseline steps without shape autofit, got {(lines[0].BaselineY - lines[1].BaselineY).ToString("0.###", CultureInfo.InvariantCulture)}.");
    }

    public static void PptxSyntheticTextBoxShapeAutoFitUsesTightCompatibleLineSpacing()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr compatLnSpc="1"><a:spAutoFit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1200"/><a:t>First</a:t></a:r><a:br/><a:r><a:rPr sz="1200"/><a:t>Second</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        TestAssert.True(lines.All(line => line.LineSpacingKind == "Multiple"), "Expected shape-autofit compatLnSpc to keep a multiple line-spacing model.");
        TestAssert.True(lines.All(line => Math.Abs(line.Advance - 13.2d) < 0.01d), $"Expected shape-autofit compatLnSpc to use Office's tight default line advance, got {string.Join(",", lines.Select(line => line.Advance.ToString("0.###", CultureInfo.InvariantCulture)))}.");
        TestAssert.True(Math.Abs((lines[0].BaselineY - lines[1].BaselineY) - 13.2d) < 0.01d, $"Expected shape-autofit compatible line spacing to tighten default baseline steps, got {(lines[0].BaselineY - lines[1].BaselineY).ToString("0.###", CultureInfo.InvariantCulture)}.");
    }

    public static void PptxSyntheticShapeAutoFitExplicitParagraphSpacingKeepsActualAnchorLineGrid()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree>
                  <p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2286000" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr compatLnSpc="1" anchor="ctr" anchorCtr="0" lIns="0" rIns="0" tIns="0" bIns="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:pPr><a:spcBef><a:spcPct val="0"/></a:spcBef><a:spcAft><a:spcPts val="600"/></a:spcAft></a:pPr><a:r><a:rPr sz="1200"/><a:t>Control first</a:t></a:r><a:br/><a:r><a:rPr sz="1200"/><a:t>Control second</a:t></a:r><a:br/><a:r><a:rPr sz="1200"/><a:t>Control third</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp>
                  <p:sp>
                    <p:spPr><a:xfrm><a:off x="3657600" y="914400"/><a:ext cx="2286000" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr compatLnSpc="1" anchor="ctr" anchorCtr="0" lIns="0" rIns="0" tIns="0" bIns="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:pPr><a:spcBef><a:spcPct val="0"/></a:spcBef><a:spcAft><a:spcPts val="600"/></a:spcAft></a:pPr><a:r><a:rPr sz="1200"/><a:t>Autofit first</a:t></a:r><a:br/><a:r><a:rPr sz="1200"/><a:t>Autofit second</a:t></a:r><a:br/><a:r><a:rPr sz="1200"/><a:t>Autofit third</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextFrameLayoutSnapshot[] frames = PptxRenderer.InspectTextLayout(document, package, 0).Frames.ToArray();
        PptxTextLineLayoutSnapshot[] controlLines = frames[0].Paragraphs.SelectMany(paragraph => paragraph.Lines).ToArray();
        PptxTextLineLayoutSnapshot[] autofitLines = frames[1].Paragraphs.SelectMany(paragraph => paragraph.Lines).ToArray();

        TestAssert.Equal(3, controlLines.Length);
        TestAssert.Equal(3, autofitLines.Length);
        TestAssert.True(autofitLines.All(line => line.LineSpacingKind == "Default"), "Expected explicit paragraph spacing to keep shape-autofit compatLnSpc on the normal default line-spacing model.");
        TestAssert.True(autofitLines.All(line => Math.Abs(line.Advance - 14.4d) < 0.01d), $"Expected explicit paragraph spacing to keep the normal 12pt default advance, got {string.Join(",", autofitLines.Select(line => line.Advance.ToString("0.###", CultureInfo.InvariantCulture)))}.");
        TestAssert.True(Math.Abs(autofitLines[0].BaselineY - controlLines[0].BaselineY) < 0.25d, $"Expected shape-autofit explicit paragraph spacing to use the same actual-line-box middle anchor as noAutofit, got {autofitLines[0].BaselineY.ToString("0.###", CultureInfo.InvariantCulture)} vs {controlLines[0].BaselineY.ToString("0.###", CultureInfo.InvariantCulture)}.");
    }

    public static void PptxSyntheticTextBoxCompatibleLineSpacingKeepsWrappedDefaultAdvance()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="914400" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr compatLnSpc="1" lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1200"/><a:t>Alpha Beta Gamma Delta</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.True(lines.Length >= 2, "Expected narrow text box to wrap without manual line breaks.");
        TestAssert.True(lines.All(line => line.LineSpacingKind == "Default"), "Expected compatLnSpc not to replace default spacing for ordinary wrapped lines.");
        TestAssert.True(lines.All(line => Math.Abs(line.Advance - 14.4d) < 0.01d), $"Expected wrapped lines to keep Office's normal 12pt default advance, got {string.Join(",", lines.Select(line => line.Advance.ToString("0.###", CultureInfo.InvariantCulture)))}.");
    }

    public static void PptxCffFontSubstitutesFallbackWithDiagnostic()
    {
        byte[] cffBytes = TestFontBuilder.CreateCffKindFont("CffFamily");
        byte[] fallbackBytes = TestFontBuilder.CreateTestFont();
        string input = WriteCffProbePackage();
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(
            input,
            output,
            new OoxPdfOptions { FontResolver = new CffFallbackPptxResolver(cffBytes, fallbackBytes), DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.True(DocxTests.CountPdfTextShows(pdf) >= 1, "Substituted text must be painted.");
        TestAssert.DoesNotContain("CffFamily", pdf);
        TestAssert.Contains("TestFont", pdf);
        OoxPdfDiagnostic warning = TestAssert.NotNull(diagnostics.SingleOrDefault(diagnostic => diagnostic.Id == "FONT_UNSUPPORTED_OUTLINES"));
        TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
        TestAssert.Contains("CffFamily", warning.Message);
        TestAssert.Equal("Per-glyph fallback typeface", warning.Fallback);
    }

    public static void PptxCffSubstitutionMatchesTrueTypeRendering()
    {
        byte[] cffBytes = TestFontBuilder.CreateCffKindFont("CffFamily");
        byte[] fallbackBytes = TestFontBuilder.CreateTestFont();
        string input = WriteCffProbePackage();
        string cffOutput = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var cffDiagnostics = new List<OoxPdfDiagnostic>();
        OoxPdfConverter.Convert(
            input,
            cffOutput,
            new OoxPdfOptions { FontResolver = new CffFallbackPptxResolver(cffBytes, fallbackBytes), DiagnosticSink = cffDiagnostics.Add });
        string ttOutput = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var ttDiagnostics = new List<OoxPdfDiagnostic>();
        OoxPdfConverter.Convert(
            input,
            ttOutput,
            new OoxPdfOptions { FontResolver = new CffFallbackPptxResolver(cffBytes, fallbackBytes, emitCff: false), DiagnosticSink = ttDiagnostics.Add });

        TestAssert.Equal(File.ReadAllText(ttOutput, Encoding.ASCII), File.ReadAllText(cffOutput, Encoding.ASCII));
        TestAssert.True(!ttDiagnostics.Any(diagnostic => diagnostic.Id == "FONT_UNSUPPORTED_OUTLINES"), "TrueType rendering must not report a substitution.");
        TestAssert.True(cffDiagnostics.Any(diagnostic => diagnostic.Id == "FONT_UNSUPPORTED_OUTLINES"), "CFF rendering must report the substitution.");
    }

    public static void PptxChartCffTextSubstitutesFallbackWithDiagnostic()
    {
        byte[] cffBytes = TestFontBuilder.CreateCffKindFont("CffFamily");
        byte[] fallbackBytes = TestFontBuilder.CreateTestFont();
        using var input = CreateCffChartPackage("Sales");
        using var cffOutput = new MemoryStream();
        var cffDiagnostics = new List<OoxPdfDiagnostic>();
        OoxPdfConverter.Convert(
            input,
            cffOutput,
            new OoxPdfOptions { InputKind = OoxPdfInputKind.Pptx, FontResolver = new CffFallbackPptxResolver(cffBytes, fallbackBytes, matchAllFamilies: true), DiagnosticSink = cffDiagnostics.Add });
        input.Position = 0;
        using var ttOutput = new MemoryStream();
        var ttDiagnostics = new List<OoxPdfDiagnostic>();
        OoxPdfConverter.Convert(
            input,
            ttOutput,
            new OoxPdfOptions { InputKind = OoxPdfInputKind.Pptx, FontResolver = new CffFallbackPptxResolver(cffBytes, fallbackBytes, emitCff: false), DiagnosticSink = ttDiagnostics.Add });

        byte[] cffPdfBytes = cffOutput.ToArray();
        string cffPdf = Encoding.ASCII.GetString(cffPdfBytes);
        TestAssert.True(DocxTests.CountPdfTextShows(cffPdf) >= 1, "Substituted chart text must be painted.");
        TestAssert.DoesNotContain("CffFamily", cffPdf);
        TestAssert.True(cffDiagnostics.Any(diagnostic => diagnostic.Id == "FONT_UNSUPPORTED_OUTLINES"), "Chart CFF rendering must report the substitution.");
        TestAssert.True(ttOutput.ToArray().AsSpan().SequenceEqual(cffPdfBytes),
            "Chart CFF substitution must produce the same PDF as requesting the TrueType fallback directly.");
        TestAssert.True(!ttDiagnostics.Any(diagnostic => diagnostic.Id == "FONT_UNSUPPORTED_OUTLINES"), "TrueType rendering must not report a substitution.");
    }

    internal static MemoryStream CreateCffChartPackage(string title)
    {
        return TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/_rels/slide1.xml.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
                </Relationships>
                """,
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree>
                    <p:graphicFrame><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="3657600"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """,
            ["ppt/charts/chart1.xml"] = $$"""
                <?xml version="1.0" encoding="UTF-8"?>
                <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"><a:latin typeface="CffFamily"/></a:rPr><a:t>{{title}}</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:bubbleChart>
                  <c:dLbls><c:showVal val="0"/><c:showBubbleSize val="1"/><c:dLblPos val="t"/><c:numFmt formatCode="0"/></c:dLbls>
                  <c:ser>
                    <c:tx><c:strLit><c:pt idx="0"><c:v>Demand</c:v></c:pt></c:strLit></c:tx>
                    <c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></c:spPr>
                    <c:xVal><c:numLit><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>3</c:v></c:pt><c:pt idx="2"><c:v>5</c:v></c:pt></c:numLit></c:xVal>
                    <c:yVal><c:numLit><c:pt idx="0"><c:v>2</c:v></c:pt><c:pt idx="1"><c:v>3</c:v></c:pt><c:pt idx="2"><c:v>5</c:v></c:pt></c:numLit></c:yVal>
                    <c:bubbleSize><c:numLit><c:formatCode>0</c:formatCode><c:pt idx="0"><c:v>9</c:v></c:pt><c:pt idx="1"><c:v>16</c:v></c:pt><c:pt idx="2"><c:v>4</c:v></c:pt></c:numLit></c:bubbleSize>
                  </c:ser>
                </c:bubbleChart></c:plotArea></c:chart></c:chartSpace>
                """
        });
    }

    private static string WriteCffProbePackage()
    {
        return TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld>
                    <p:spTree>
                      <p:sp>
                        <p:spPr>
                          <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/></a:xfrm>
                          <a:prstGeom prst="rect"/>
                          <a:noFill/>
                        </p:spPr>
                        <p:txBody>
                          <a:bodyPr/>
                          <a:lstStyle/>
                          <a:p><a:r><a:rPr lang="en-US" sz="2400"><a:latin typeface="CffFamily"/></a:rPr><a:t>Hello</a:t></a:r></a:p>
                        </p:txBody>
                      </p:sp>
                    </p:spTree>
                  </p:cSld>
                </p:sld>
                """
        });
    }

    private sealed class CffFallbackPptxResolver(byte[] cffBytes, byte[] fallbackBytes, bool emitCff = true, string[]? cffFamilies = null, bool matchAllFamilies = false) : IFontResolver, IFontCatalog
    {
        public FontFaceResolution Resolve(FontRequest request)
        {
            bool cff = emitCff && (matchAllFamilies ? !request.FamilyName.Equals("FallbackFamily", StringComparison.OrdinalIgnoreCase) : (cffFamilies ?? ["CffFamily"]).Contains(request.FamilyName, StringComparer.OrdinalIgnoreCase));
            return new FontFaceResolution(
                request.FamilyName,
                cff ? "CffFamily" : "FallbackFamily",
                new FontStyleKey(request.Bold, request.Italic, request.Bold ? 700 : 400, 0, false),
                new MemoryFontProgramSource(cff ? "cff-test" : "tt-test", cff ? cffBytes : fallbackBytes),
                IsFallback: false);
        }

        public IReadOnlyList<FontFaceResolution> GetDiscoveredFonts()
        {
            return [Resolve(new FontRequest("FallbackFamily", false, false))];
        }
    }

}
