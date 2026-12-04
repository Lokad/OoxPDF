using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxRectangularSvgBackingSurvivesDisjointPictureFill()
    {
        const string fixture = "docx-svg-alpha";
        const string green = "00FF00";
        XNamespace drawing = OoxNamespaces.DrawingNamespace;
        XNamespace picture = OoxNamespaces.PictureNamespace;
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var diagnostics = new List<OoxPdfDiagnostic>();
            foreach (bool flip in new[] { false, true })
            {
                PdfPage control = Render(disjoint: false, backed: true, flip);
                PdfPage disjoint = Render(disjoint: true, backed: true, flip);
                PdfPage withoutBacking = Render(disjoint: true, backed: false, flip);
                AssertMatchingBacking(control, disjoint);
                TestAssert.True(!DocxParagraphShadingTests.ReadRectangles(withoutBacking.Content).Any(r => r.Color == green),
                    "An explicit no-fill leaves the authored frame unpainted.");
                TestAssert.Equal(DocxPageFootnoteNumberingTests.DecodeText(control), DocxPageFootnoteNumberingTests.DecodeText(disjoint));
                TestAssert.Equal(0, disjoint.Images.Count);
            }
            TestAssert.Equal(0, diagnostics.Count);

            PdfPage Render(bool disjoint, bool backed, bool flip)
            {
                var input = ReadMutation(fixture, mode, false, false, (xml, _, _) =>
                {
                    var properties = xml.Descendants(picture + "spPr").Single();
                    properties.Add(backed ? new XElement(drawing + "solidFill", new XElement(drawing + "srgbClr", new XAttribute("val", green)))
                        : new XElement(drawing + "noFill"));
                    if (flip) properties.Element(drawing + "xfrm")!.SetAttributeValue("flipH", "1");
                    if (disjoint)
                    {
                        var rectangle = xml.Descendants(drawing + "fillRect").Single();
                        rectangle.SetAttributeValue("l", "100000");
                        rectangle.SetAttributeValue("r", "-50000");
                    }
                    else
                    {
                        xml.Descendants(drawing + "blip").Single().AddFirst(new XElement(drawing + "alphaModFix", new XAttribute("amt", "0")));
                    }
                });
                return renderer.RenderPagesAsync(input, diagnostics.Add, default).ToBlockingEnumerable().Single();
            }
        }

        static void AssertMatchingBacking(PdfPage control, PdfPage disjoint)
        {
            var expected = DocxParagraphShadingTests.ReadRectangles(control.Content).Single(r => r.Color == green);
            var actual = DocxParagraphShadingTests.ReadRectangles(disjoint.Content).Single(r => r.Color == green);
            TestAssert.Equal((expected.X, expected.Y, expected.Width, expected.Height), (actual.X, actual.Y, actual.Width, actual.Height));
        }
    }

    public static void DocxRectangularSvgPictureBackingMatchesSameFramePaint()
    {
        const string fixture = "docx-svg-alpha";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        const string green = "00FF00";
        XNamespace a = OoxNamespaces.DrawingNamespace;
        var renderer = MathContentControlRenderer(mode);
        var diagnostics = new List<OoxPdfDiagnostic>();
        var ordinary = Render(ReadMutation(fixture, mode, false, false));
        var shape = Render(ReadShapeBacking());
        var svg = Render(ReadMutation(fixture, mode, false, false, (xml, _, _) =>
        {
            var root = xml.Root!;
            XNamespace ns = root.Name.Namespace;
            var foreground = root.Element(ns + "rect")!;
            foreground.AddBeforeSelf(new XElement(ns + "rect", new XAttribute("width", "120"),
                new XAttribute("height", "60"), new XAttribute("fill", "#" + green)));
        }, partOverride: "word/media/vector.svg"));

        var frame = Regex.Match(svg.Content, @"(?m)^([-\d.]+) ([-\d.]+) (144) (72) re W n\r?$");
        TestAssert.True(frame.Success && svg.Content.Contains("0 1 0 rg", StringComparison.Ordinal),
            "The SVG control paints green over the retained Word picture frame.");
        var backing = DocxParagraphShadingTests.ReadRectangles(shape.Content).Single(rect => rect.Color == green);
        TestAssert.Equal((double.Parse(frame.Groups[1].Value, CultureInfo.InvariantCulture),
            double.Parse(frame.Groups[2].Value, CultureInfo.InvariantCulture), 144d, 72d),
            (backing.X, backing.Y, backing.Width, backing.Height));
        int gradient = shape.Content.IndexOf(" sh", StringComparison.Ordinal);
        TestAssert.True(gradient > backing.Position, "The backing paints before the overlapping transparent gradient.");
        TestAssert.Equal(ordinary.Shadings.Count, shape.Shadings.Count);
        TestAssert.Equal(DocxPageFootnoteNumberingTests.DecodeText(ordinary), DocxPageFootnoteNumberingTests.DecodeText(shape));
        foreach (XElement color in new[]
        {
            new XElement(a + "srgbClr", new XAttribute("val", "FF00FF"), new XElement(a + "inv")),
            new XElement(a + "scrgbClr", new XAttribute("r", "0"), new XAttribute("g", "100000"), new XAttribute("b", "0")),
            new XElement(a + "prstClr", new XAttribute("val", "lime")),
            new XElement(a + "hslClr", new XAttribute("hue", "7200000"), new XAttribute("sat", "100000"), new XAttribute("lum", "50000"))
        })
        {
            TestAssert.Equal(shape.Content, Render(ReadShapeBacking(color)).Content);
            TestAssert.Equal(ordinary.Content, Render(ReadShapeBacking(color, alpha: "0")).Content);
        }
        TestAssert.Equal(shape.Content, Render(ReadShapeBacking(
            precedingColor: new XElement(a + "prstClr", new XAttribute("val", "red")))).Content);
        TestAssert.Equal(ordinary.Content, Render(ReadShapeBacking(alpha: "0")).Content);
        TestAssert.Equal(ordinary.Content, Render(ReadShapeBacking(noFill: true)).Content);
        TestAssert.True(diagnostics.Count == 0, "Both picture layers and neutral controls convert without diagnostics.");

        PdfPage Render(DocxDocument source) =>
            renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single();

        DocxDocument ReadShapeBacking(XElement? color = null, string? alpha = null, bool noFill = false,
            XElement? precedingColor = null) =>
            ReadMutation(fixture, mode, false, false, (xml, _, _) =>
            {
                var shapeProperties = xml.Descendants(OoxNamespaces.PictureNamespace + "spPr").Single();
                var declaration = color is null ? new XElement(a + "srgbClr", new XAttribute("val", green)) : new XElement(color);
                if (alpha is not null) declaration.Add(new XElement(a + "alpha", new XAttribute("val", alpha)));
                shapeProperties.Add(noFill ? new XElement(a + "noFill") :
                    new XElement(a + "solidFill", precedingColor, declaration));
            });
    }

    public static void DocxRectangularSvgPictureBackingUsesMappedThemeAcrossViews()
    {
        XNamespace drawing = OoxNamespaces.DrawingNamespace;
        XNamespace word = OoxNamespaces.WordprocessingNamespace;
        XNamespace packageRelationships = OoxNamespaces.PackageRelationshipsNamespace;
        XNamespace contentTypes = OoxNamespaces.ContentTypesNamespace;
        var theme = new XElement(drawing + "theme", new XElement(drawing + "themeElements",
            new XElement(drawing + "clrScheme", new XAttribute("name", "Picture"),
                new XElement(drawing + "accent1", Color("srgbClr", "156082")),
                new XElement(drawing + "accent2", Color("srgbClr", "FF00FF")))));
        var settings = new XElement(word + "settings", new XElement(word + "clrSchemeMapping",
            new XAttribute(word + "accent1", "accent2"), new XAttribute(word + "t1", "accent2")));

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            PdfPage literal = Render(Color("srgbClr", "00FF00", new XElement(drawing + "alpha", new XAttribute("val", "37500"))));
            TestAssert.True(literal.ExtGStates.Any(state => state.FillAlpha == 0.375),
                "The reference paints a partially transparent backing.");

            foreach (string role in new[] { "accent1", "tx1" })
            {
                PdfPage mapped = Render(Color("schemeClr", role, new XElement(drawing + "inv"),
                    new XElement(drawing + "alpha", new XAttribute("val", "37500"))));
                TestAssert.Equal(literal.Content, mapped.Content);
                TestAssert.True(literal.ExtGStates.SequenceEqual(mapped.ExtGStates),
                    "The mapped and literal backings must use the same opacity.");
            }

            string unbacked = Render(null).Content;
            TestAssert.Equal(unbacked, Render(Color("schemeClr", "phClr")).Content);
            TestAssert.Equal(unbacked, Render(Color("schemeClr", "accent3")).Content);
            TestAssert.Equal(unbacked, Render(Color("schemeClr", "accent1",
                new XElement(drawing + "alpha", new XAttribute("val", "0")))).Content);

            PdfPage Render(XElement? color)
            {
                var input = ReadMutation("docx-svg-alpha", mode, false, false, (xml, _, _) =>
                {
                    if (color is not null)
                        xml.Descendants(OoxNamespaces.PictureNamespace + "spPr").Single()
                            .Add(new XElement(drawing + "solidFill", new XElement(color)));
                }, packageChange: AddTheme);
                return renderer.RenderPagesAsync(input, null, default).ToBlockingEnumerable().Single();
            }
        }

        XElement Color(string name, string value, params XElement[] transforms) =>
            new(drawing + name, new XAttribute("val", value), transforms);

        void AddTheme(ZipArchive zip)
        {
            const string themeName = "theme/theme1.xml";
            const string settingsName = "settings.xml";
            using (var stream = zip.CreateEntry("word/" + themeName).Open()) theme.Save(stream);
            using (var stream = zip.CreateEntry("word/" + settingsName).Open()) settings.Save(stream);
            EditPart(zip, "word/_rels/document.xml.rels", root => root.Add(
                Relationship("theme", themeName), Relationship("settings", settingsName)));
            EditPart(zip, "[Content_Types].xml", root => root.Add(
                Override(themeName, "application/vnd.openxmlformats-officedocument.theme+xml"),
                Override(settingsName, "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml")));

            XElement Relationship(string type, string target) => new(packageRelationships + "Relationship",
                new XAttribute("Id", type), new XAttribute("Type", OoxNamespaces.RelationshipsNamespace.NamespaceName + "/" + type),
                new XAttribute("Target", target));
            XElement Override(string target, string mime) => new(contentTypes + "Override",
                new XAttribute("PartName", "/word/" + target), new XAttribute("ContentType", mime));
        }
    }
}
