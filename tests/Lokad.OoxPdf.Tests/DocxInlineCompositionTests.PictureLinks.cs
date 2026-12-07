using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxInlinePictureLinksFollowPaintedFramesAndPreserveParentContent()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent picture origins use installed Windows fonts.");
        CheckInlinePictureLinks(null, compareWord: true);
    }

    internal static void CheckInlinePictureLinks(IFontResolver? resolver, bool compareWord)
    {
        using var gold = ReadInlineBoxMathGold("inline-picture-links-office.json");
        var parents = new Dictionary<(OoxPdfDocxMarkupMode Mode, string Input), (string Content, int ImageCount)>();
        foreach (var row in gold.RootElement.GetProperty("Rows").EnumerateArray())
        {
            bool final = row.GetProperty("Mode").GetString() == "final-preserve";
            var mode = final ? OoxPdfDocxMarkupMode.Final : OoxPdfDocxMarkupMode.AllMarkup;
            var renderer = new DocxRenderer(resolver, mode, final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var source = ReadMutation("InlineBoxMath/" + row.GetProperty("Id").GetString(), mode, false, false);
            var page = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            string parentInput = row.GetProperty("SourceInput").GetString()!;
            var key = (mode, parentInput);
            if (!parents.TryGetValue(key, out var before))
            {
                var parent = ReadMutation("InlineBoxMath/" + Path.GetFileNameWithoutExtension(parentInput), mode, false, false);
                var parentPage = renderer.RenderPagesAsync(parent, null, default).ToBlockingEnumerable().Single();
                before = (parentPage.Content, parentPage.Images.Count);
                parents.Add(key, before);
            }
            TestAssert.Equal(before.Content, page.Content);
            TestAssert.Equal(before.ImageCount, page.Images.Count);
            var image = page.Images.Single();
            var links = page.Annotations.Where(link => link.Uri == row.GetProperty("TargetUri").GetString()).ToArray();
            TestAssert.Equal(row.GetProperty("ExpectedUriCount").GetInt32(), links.Length);
            if (links.Length == 0) continue;
            var link = links.Single();
            var draw = Regex.Match(page.Content, @"([-\d.]+) 0 0 ([-\d.]+) ([-\d.]+) ([-\d.]+) cm\s+/" + Regex.Escape(image.ResourceName) + @" Do");
            TestAssert.True(draw.Success, "The clickable region belongs to an actual axis-aligned raster draw.");
            double Number(int index) => double.Parse(draw.Groups[index].Value, CultureInfo.InvariantCulture);
            TestAssert.True(Math.Abs(link.X - Number(3)) <= .001d, "Link X follows the painted frame.");
            TestAssert.True(Math.Abs(link.Y - Number(4)) <= .001d, "Link Y follows the painted frame.");
            TestAssert.True(Math.Abs(link.Width - Number(1)) <= .001d, "Link width follows the painted frame.");
            TestAssert.True(Math.Abs(link.Height - Number(2)) <= .001d, "Link height follows the painted frame.");
            if (compareWord && row.GetProperty("WordLinkGeometryAdmitted").GetBoolean())
            {
                var rect = row.GetProperty("WordLinks")[0].GetProperty("Rect");
                double[] actual = [link.X, page.Height - link.Y - link.Height, link.X + link.Width, page.Height - link.Y];
                for (int index = 0; index < actual.Length; index++)
                    TestAssert.True(Math.Abs(actual[index] - rect[index].GetDouble()) <= 1d, "Final URI bounds retain the original Word geometry gate.");
            }
        }
    }

    public static void DocxInlinePictureLinksUseSelectedPictureClickWhenFrameHasNoClick()
    {
        const string uri = "https://example.invalid/public-picture";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (string container in new[] { "body", "cell" })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            string input = "InlineBoxMath/inline-picture-link-properties-" + container;
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(resolver, mode, geometry);
            var control = renderer.RenderPagesAsync(ReadMutation(input, mode, false, false), null, default)
                .ToBlockingEnumerable().Single();
            var expected = control.Annotations.Single(link => link.Uri == uri);
            foreach (bool move in new[] { true, false })
            {
                var source = ReadMutation(input, mode, false, false, (xml, _, _) =>
                {
                    var click = xml.Descendants(WordprocessingDrawingNamespace + "docPr")
                        .Elements(DrawingNamespace + "hlinkClick").Single();
                    var properties = xml.Descendants(PictureNamespace + "pic")
                        .Elements(PictureNamespace + "nvPicPr").Elements(PictureNamespace + "cNvPr").Single();
                    var pictureClick = new XElement(click);
                    if (move) click.Remove();
                    else pictureClick.SetAttributeValue(RelationshipsNamespace + "id", "missing");
                    properties.AddFirst(pictureClick);
                });
                var page = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
                TestAssert.Equal(control.Content, page.Content);
                TestAssert.Equal(1, page.Images.Count);
                TestAssert.Equal(expected, page.Annotations.Single(link => link.Uri is not null));
            }
        }
    }

    public static void DocxInlinePictureLinksKeepUnsupportedActionsAndTransformsUnlinked()
    {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        foreach (string variant in new[] { "missing", "action", "hover", "rotation" })
        {
            var source = ReadMutation("InlineBoxMath/inline-picture-link-properties-body", OoxPdfDocxMarkupMode.Final, false, false,
                (xml, _, _) =>
                {
                    var click = xml.Descendants(a + "hlinkClick").Single();
                    if (variant == "missing") click.SetAttributeValue(r + "id", "missing");
                    if (variant == "action") click.SetAttributeValue("action", "ppaction://hlinkshowjump?jump=nextslide");
                    if (variant == "hover") click.Name = a + "hlinkHover";
                    if (variant == "rotation") xml.Descendants(a + "xfrm").First().SetAttributeValue("rot", "5400000");
                });
            var renderer = new DocxRenderer(new MapFontResolver([], "Courier"), OoxPdfDocxMarkupMode.Final,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
            var page = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            TestAssert.Equal(1, page.Images.Count);
            TestAssert.Equal(0, page.Annotations.Count(link => link.Uri is not null));
            using var cancellation = new CancellationTokenSource(); cancellation.Cancel();
            TestAssert.Throws<OperationCanceledException>(() => renderer.RenderPagesAsync(source, null, cancellation.Token).ToBlockingEnumerable().ToArray());
        }
    }

    public static void DocxInlinePictureLinksRequireDecodedAndUnclippedPaint()
    {
        var source = ReadMutation("InlineBoxMath/inline-picture-link-properties-body", OoxPdfDocxMarkupMode.Final, false, false);
        var paragraph = source.Paragraphs.Single(paragraph => paragraph.Images.Count != 0);
        var broken = paragraph.Images.Single() with { Bytes = [0, 1, 2, 3] };
        var replacement = paragraph with { Images = [broken], InlineContent = TestAssert.NotNull(paragraph.InlineContent)
            .Select(item => item is DocxInlinePicture ? new DocxInlinePicture(broken) : item).ToArray() };
        var document = source with { BodyElements = source.BodyElements.Select(item =>
            item is DocxParagraphElement p && ReferenceEquals(p.Paragraph, paragraph) ? new DocxParagraphElement(replacement) : item).ToArray() };
        var diagnostics = new List<OoxPdfDiagnostic>();
        var renderer = new DocxRenderer(new MapFontResolver([], "Courier"), OoxPdfDocxMarkupMode.Final,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var page = renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
        TestAssert.Equal(0, page.Images.Count);
        TestAssert.Equal(0, page.Annotations.Count(link => link.Uri is not null));
        TestAssert.Equal(1, diagnostics.Count(diagnostic => diagnostic.Id == "IMAGE_UNSUPPORTED_FORMAT"));

        var clipped = ReadMutation("InlineBoxMath/inline-picture-link-properties-cell", OoxPdfDocxMarkupMode.Final, false, false,
            (xml, w, _) =>
            {
                var row = xml.Descendants(w + "tr").Single();
                var properties = row.Element(w + "trPr");
                if (properties is null) { properties = new XElement(w + "trPr"); row.AddFirst(properties); }
                properties.Elements(w + "trHeight").Remove();
                properties.Add(new XElement(w + "trHeight", new XAttribute(w + "val", "20"), new XAttribute(w + "hRule", "exact")));
            });
        var clippedPage = renderer.RenderPagesAsync(clipped, null, default).ToBlockingEnumerable().Single();
        TestAssert.Equal(1, clippedPage.Images.Count);
        TestAssert.Equal(0, clippedPage.Annotations.Count(link => link.Uri is not null));
    }

    public static void DocxInlineVmlHrefUsesItsOwnPaintedPictureFrame()
    {
        const string fixture = "CompositionProbes/cached-picture-result-vml-baseline";
        const string uri = "https://example.invalid/picture?q=owner%20frame#jump";
        XNamespace office = "urn:schemas-microsoft-com:office:office";
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            var control = Render(null);
            foreach (string owner in new[] { "shape", "rect" })
            {
                var linked = Render(shape =>
                {
                    shape.Name = VmlNamespace + owner;
                    shape.SetAttributeValue("href", uri);
                });
                TestAssert.Equal(control.Content, linked.Content);
                var picture = ReadPictureBounds(linked).Single().Bounds;
                var annotation = linked.Annotations.Single(link => link.Uri is not null);
                TestAssert.Equal(uri, annotation.Uri);
                TestAssert.True(Math.Abs(annotation.X - picture.X) < .001d && Math.Abs(annotation.Y - picture.Y) < .001d &&
                    Math.Abs(annotation.Width - picture.Width) < .001d && Math.Abs(annotation.Height - picture.Height) < .001d,
                    "The annotation covers the native picture frame.");
            }

            var relative = Render(shape => shape.SetAttributeValue("href", "other-page.html"));
            var imageData = Render(shape => shape.Element(VmlNamespace + "imagedata")!.SetAttributeValue(office + "href", uri));
            foreach (var unlinked in new[] { relative, imageData })
            {
                TestAssert.Equal(control.Content, unlinked.Content);
                TestAssert.True(control.Annotations.SequenceEqual(unlinked.Annotations), "Non-owner targets preserve the baseline annotations.");
            }

            var (zero, zeroLines) = RenderExactLine("0");
            var (baselinePicture, _) = ReadPictureBounds(zero).Single();
            foreach (var (position, offset) in new[] { ("+10", 5d), ("-30", -15d) })
            {
                var (positioned, lines) = RenderExactLine(position);
                var (picture, clip) = ReadPictureBounds(positioned).Single();
                TestAssert.True(zeroLines.SequenceEqual(lines), "Signed image placement preserves both fixed prose baselines.");
                TestAssert.Equal(baselinePicture with { Y = baselinePicture.Y + offset }, picture);
                TestAssert.True(clip.Y <= picture.Y && clip.Y + clip.Height >= picture.Y + picture.Height,
                    "The stored VML raster paints in full even when its signed offset overhangs its exact body line.");
                var annotation = positioned.Annotations.Single(link => link.Uri == uri);
                TestAssert.True(Math.Abs(annotation.X - picture.X) < .001d && Math.Abs(annotation.Y - picture.Y) < .001d &&
                    Math.Abs(annotation.Width - picture.Width) < .001d && Math.Abs(annotation.Height - picture.Height) < .001d,
                    "The stored picture's URI follows the full positioned raster.");
            }
            TestAssert.Equal(RenderExactLine("0", isAbsolute: true).Page.Content,
                RenderExactLine("-30", isAbsolute: true).Page.Content);

            PdfPage Render(Action<XElement>? edit)
            {
                var source = ReadMutation(fixture, mode, false, false, (xml, _, _) =>
                    edit?.Invoke(xml.Descendants(VmlNamespace + "shape").Single()));
                return renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            }

            (PdfPage Page, double[] Lines) RenderExactLine(string position, bool isAbsolute = false)
            {
                XNamespace w = WordprocessingNamespace;
                var source = ReadMutation(fixture, mode, false, false, (xml, _, _) =>
                {
                    var body = xml.Root!.Element(w + "body")!;
                    var picture = body.Descendants(w + "pict").Single();
                    var shape = picture.Element(VmlNamespace + "shape")!;
                    shape.SetAttributeValue("style", isAbsolute ? "position:absolute;width:24pt;height:24pt" : "width:24pt;height:24pt");
                    shape.SetAttributeValue("href", uri);
                    var spacing = new XElement(w + "spacing", new XAttribute(w + "before", "0"),
                        new XAttribute(w + "after", "0"), new XAttribute(w + "line", "960"),
                        new XAttribute(w + "lineRule", "exact"));
                    XElement Text(string value) => new(w + "r", new XElement(w + "t", value));
                    var line = new XElement(w + "p", new XElement(w + "pPr", spacing), Text("Before"),
                        new XElement(w + "r", new XElement(w + "rPr",
                            new XElement(w + "position", new XAttribute(w + "val", position))), picture),
                        Text("After"));
                    body.ReplaceNodes(line, new XElement(w + "p", Text("Following line")), body.Element(w + "sectPr")!);
                });
                var lines = renderer.InspectLayout(source).Pages.Single().Items
                    .Where(item => item.Kind == "TextLine").Select(item => item.Y).ToArray();
                TestAssert.Equal(2, lines.Length);
                return (renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single(), lines);
            }
        }
    }
}
