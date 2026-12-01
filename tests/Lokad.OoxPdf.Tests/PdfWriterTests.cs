using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using Lokad.OoxPdf;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class PdfWriterTests
{
    public static void PdfActualTextKeepsScalarEncodingAndBalancedTransactionalOwnership()
    {
        var graphics = new PdfGraphicsBuilder();
        TestAssert.Throws<ArgumentOutOfRangeException>(() => graphics.BeginActualText(0xD800));
        TestAssert.Throws<InvalidOperationException>(() => graphics.EndActualText());
        var before = graphics.MarkContent();
        graphics.BeginActualText(0x1D45D);
        var inside = graphics.MarkContent();
        TestAssert.Throws<InvalidOperationException>(() => graphics.BeginActualText(0x221A));
        TestAssert.Throws<InvalidOperationException>(() => graphics.ToString());
        graphics.EndActualText();
        TestAssert.Contains("/ActualText <FEFFD835DC5D>", graphics.ToString());
        graphics.TruncateContent(inside);
        TestAssert.Throws<InvalidOperationException>(() => graphics.ToString());
        graphics.EndActualText();
        graphics.TruncateContent(before);
        TestAssert.Equal(string.Empty, graphics.ToString());
        TestAssert.Throws<InvalidOperationException>(() => graphics.EndActualText());
        graphics.BeginActualText(0x221A);
        graphics.FillRectangle(10d, 20d, 1d, 30d);
        graphics.EndActualText();
        graphics.BeginActualText(sourceCodePoint: null);
        graphics.FillRectangle(10.35d, 20d, 1d, 30d);
        graphics.EndActualText();
        TestAssert.Contains("/ActualText <FEFF221A>", graphics.ToString());
        TestAssert.Contains("/ActualText <FEFF>", graphics.ToString());
        PdfContentValidator.ValidatePage(new PdfPage(100d, 100d, graphics.ToString()), 0, default);
    }

    public static void PdfActualTextValidationRejectsStrayAndUnclosedMarkedContent()
    {
        foreach (string content in new[] { "EMC", "/Span << /ActualText <FEFF221A> >> BDC", "/Artifact BMC" })
            TestAssert.Throws<InvalidDataException>(() => PdfContentValidator.ValidatePage(new PdfPage(100d, 100d, content), 0, default));
        PdfContentValidator.ValidatePage(new PdfPage(100d, 100d, "/Artifact BMC\n/Span << /ActualText <FEFF221A> >> BDC\nEMC\nEMC"), 0, default);
    }

    public static void PdfWriterEscapesLongUnicodeUriWithoutStackGrowth()
    {
        const int count = 100_000;
        string uri = "https://example.invalid/" + new string('\u00e9', count) + "\U0001f600 (x)\\y";
        string expected = "https://example.invalid/" + string.Concat(Enumerable.Repeat("%C3%A9", count)) + "%F0%9F%98%80%20\\(x\\)\\\\y";

        TestAssert.Equal(expected, PdfDocumentWriter.EscapePdfUriString(uri));
    }

    public static void WritesSingleBlankPagePdfStructure()
    {
        string pdf = WritePdfText(new[] { new PdfPage(612, 792) });

        TestAssert.Contains("%PDF-1.7", pdf);
        TestAssert.Contains("<< /Type /Catalog /Pages 2 0 R >>", pdf);
        TestAssert.Contains("<< /Type /Pages /Count 1 /Kids [3 0 R] >>", pdf);
        TestAssert.Contains("/MediaBox [0 0 612 792]", pdf);
        TestAssert.Contains("xref", pdf);
        TestAssert.Contains("trailer", pdf);
        TestAssert.Contains("/Root 1 0 R", pdf);
        TestAssert.Contains("%%EOF", pdf);
    }

    public static void WritesMultipleBlankPagesWithPageSizes()
    {
        string pdf = WritePdfText(new[] { new PdfPage(960, 540), new PdfPage(595.276, 841.89) });

        TestAssert.Contains("<< /Type /Pages /Count 2 /Kids [3 0 R 5 0 R] >>", pdf);
        TestAssert.Contains("/MediaBox [0 0 960 540]", pdf);
        TestAssert.Contains("/MediaBox [0 0 595.276 841.89]", pdf);
        TestAssert.Equal(2, pdf.AsSpan().Count("/Type /Page /Parent"));
    }

    public static void WritesDrawingOperators()
    {
        var graphics = new PdfGraphicsBuilder();
        graphics.SetFillRgb(255, 0, 0);
        graphics.FillRectangle(10, 20, 30, 40);
        graphics.SetStrokeRgb(0, 0, 255);
        graphics.SetLineWidth(2);
        graphics.StrokeLine(0, 0, 100, 100);
        graphics.FillEllipse(10, 10, 20, 20);

        string pdf = WritePdfText(new[] { new PdfPage(200, 200, graphics.ToString()) });

        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.Contains("10 20 30 40 re f", pdf);
        TestAssert.Contains("0 0 1 RG", pdf);
        TestAssert.Contains("2 w", pdf);
        TestAssert.Contains("0 0 m 100 100 l S", pdf);
        TestAssert.Contains(" c", pdf);
    }

    public static void WritesGrayColorOperatorsForEqualRgbChannels()
    {
        var graphics = new PdfGraphicsBuilder();
        graphics.SetFillRgb(128, 128, 128);
        graphics.FillRectangle(10, 20, 30, 40);
        graphics.SetStrokeRgb(0, 0, 0);
        graphics.StrokeRectangle(10, 20, 30, 40);
        graphics.DrawGlyphText("F1", 12, 20, 30, 255, 255, 255, "0041", textRenderingMode: 1, strokeRed: 128, strokeGreen: 128, strokeBlue: 128, strokeWidth: 0.5d, italic: false, characterSpacing: 0d);

        PdfEmbeddedFont grayFont = PdfEmbeddedFont.Create(TestFontBuilder.LoadTestFont(), new[] { 65 }, CancellationToken.None);
        string pdf = WritePdfText(new[] { new PdfPage(200, 200, graphics.ToString(), [new PdfFontResource("F1", grayFont)]) });

        TestAssert.Contains("0.502 g", pdf);
        TestAssert.Contains("0 G", pdf);
        TestAssert.Contains("1 g", pdf);
        TestAssert.Contains("0.502 G", pdf);
        TestAssert.DoesNotContain("0.502 0.502 0.502 rg", pdf);
        TestAssert.DoesNotContain("0 0 0 RG", pdf);
        TestAssert.DoesNotContain("1 1 1 rg", pdf);
    }

    public static void WritesEvenOddClippingOperators()
    {
        var graphics = new PdfGraphicsBuilder();
        graphics.ClipRectangleEvenOdd(10, 20, 30, 40);

        string pdf = WritePdfText(new[] { new PdfPage(200, 200, graphics.ToString()) });

        TestAssert.Contains("10 20 30 40 re W* n", pdf);
    }

    public static void WritesEvenOddFillOperators()
    {
        var graphics = new PdfGraphicsBuilder();
        graphics.FillRectangleEvenOdd(10, 20, 30, 40);
        graphics.FillPolygonEvenOdd([(0d, 0d), (10d, 0d), (10d, 10d)]);

        string pdf = WritePdfText(new[] { new PdfPage(200, 200, graphics.ToString()) });

        TestAssert.Contains("10 20 30 40 re f*", pdf);
        TestAssert.Contains("0 0 m", pdf);
        TestAssert.Contains("f*", pdf);
    }

    public static void WritesEmbeddedTrueTypeFontObjects()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        OpenTypeFont font = OpenTypeFont.Load(File.ReadAllBytes(arial));
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(font, "Az".Select(c => (int)c), CancellationToken.None);
        var page = new PdfPage(200, 200, string.Empty, [new PdfFontResource("F1", embedded)]);

        string pdf = WritePdfText(new[] { page });

        TestAssert.Contains("/Subtype /Type0", pdf);
        TestAssert.Contains("/Encoding /Identity-H", pdf);
        TestAssert.Contains("/Subtype /CIDFontType2", pdf);
        TestAssert.Contains("/CIDToGIDMap /Identity", pdf);
        TestAssert.Contains("/Type /FontDescriptor", pdf);
        TestAssert.Contains("/FontFile2", pdf);
        TestAssert.Contains("/ToUnicode", pdf);
        TestAssert.Contains("beginbfchar", pdf);
        TestAssert.Contains("<0041>", pdf);
        TestAssert.Contains("/F1 ", pdf);
    }

    public static void WritesAxialShadingResources()
    {
        var graphics = new PdfGraphicsBuilder();
        graphics.ClipRectangle(10, 20, 30, 40);
        graphics.PaintAxialShading(10, 20, 40, 60, [new(0d, 255, 0, 0), new(1d, 0, 0, 255)]);
        var page = new PdfPage(100, 100, graphics.ToString(), [], [], graphics.ExtGStates, graphics.Shadings);

        string pdf = WritePdfText([page]);

        TestAssert.Contains("/Shading << /Sh1 ", pdf);
        TestAssert.Contains("/ShadingType 2", pdf);
        TestAssert.Contains("/Coords [10 20 40 60]", pdf);
        TestAssert.Contains("/C0 [1 0 0]", pdf);
        TestAssert.Contains("/C1 [0 0 1]", pdf);
        TestAssert.Contains("/Sh1 sh", pdf);
    }

    public static void RadialShadingResourcesReusePaletteAcrossPagesWithoutAliasingAxial()
    {
        PdfShadingStop[] stops = [new(0d, 255, 0, 0), new(0.5d, 0, 255, 0), new(1d, 0, 0, 255)];
        var first = new PdfGraphicsBuilder();
        first.PaintAxialShading(0, 0, 0, 1, stops);
        first.PaintShading(new PdfRadialShading(stops));
        first.PaintShading(new PdfRadialShading(stops));
        var second = new PdfGraphicsBuilder();
        second.PaintShading(new PdfRadialShading(stops));
        PdfPage[] pages = [
            new(100, 100, first.ToString(), [], [], first.ExtGStates, first.Shadings),
            new(100, 100, second.ToString(), [], [], second.ExtGStates, second.Shadings)
        ];

        string pdf = WritePdfText(pages);

        TestAssert.Equal(2, first.Shadings.Count);
        TestAssert.Equal(1, pdf.AsSpan().Count("/ShadingType 2"));
        TestAssert.Equal(1, pdf.AsSpan().Count("/ShadingType 3"));
        var pageDictionaries = Regex.Matches(pdf, @"(?m)^<< /Type /Page [^\r\n]+ >>\r?$");
        TestAssert.Equal(2, pageDictionaries.Count);

        string[] firstPaint = ReadPaintedShadingReferences(pageDictionaries[0].Value);
        string[] secondPaint = ReadPaintedShadingReferences(pageDictionaries[1].Value);
        TestAssert.Equal(3, firstPaint.Length);
        TestAssert.Equal(1, secondPaint.Length);
        TestAssert.Equal(firstPaint[1], firstPaint[2]);
        TestAssert.Equal(firstPaint[1], secondPaint[0]);
        TestAssert.Contains("/ShadingType 2", ReadObject(pdf, firstPaint[0]));
        string radial = ReadObject(pdf, secondPaint[0]);
        TestAssert.Contains("/ShadingType 3", radial);
        TestAssert.Contains("/Coords [0 0 0 0 0 1]", radial);
        TestAssert.Contains("/Bounds [0.5]", radial);
        TestAssert.Contains("/C1 [0 1 0]", radial);
        TestAssert.Contains("/C1 [0 0 1]", radial);

        string[] ReadPaintedShadingReferences(string page)
        {
            string content = ReadObject(pdf, Regex.Match(page, @"/Contents (\d+) 0 R").Groups[1].Value);
            string bindings = Regex.Match(page, @"/Shading << ([^>]*) >>").Groups[1].Value;
            return Regex.Matches(content, @"(?m)^/(Sh\d+) sh\r?$").Select(operation =>
            {
                string name = operation.Groups[1].Value;
                var binding = Regex.Match(bindings, $@"/{name} (\d+) 0 R");
                TestAssert.True(binding.Success, "Expected a local binding for " + name);
                return binding.Groups[1].Value;
            }).ToArray();
        }
    }

    internal static string ReadObject(string pdf, string number)
    {
        TestAssert.True(number.Length != 0, "Expected a PDF object reference.");
        var obj = Regex.Match(pdf, $@"(?ms)^{number} 0 obj\r?\n(.*?)^endobj\r?$");
        TestAssert.True(obj.Success, "Expected the referenced object " + number);
        return obj.Groups[1].Value;
    }

    public static void RadialSpreadFunctionsPreserveCycleBoundariesAndReflection()
    {
        PdfShadingStop[] stops = [new(0d, 255, 0, 0), new(1d, 0, 0, 255)];
        var graphics = new PdfGraphicsBuilder();
        graphics.PaintShading(new PdfRadialShading(stops));
        graphics.PaintShading(new PdfRadialShading(stops, 3));
        graphics.PaintShading(new PdfRadialShading(stops, 3, reflect: true));
        graphics.PaintShading(new PdfRadialShading(stops, 3));
        var page = new PdfPage(100, 100, graphics.ToString(), [], [], graphics.ExtGStates, graphics.Shadings);

        string pdf = WritePdfText([page]);

        TestAssert.Equal(3, graphics.Shadings.Count);
        TestAssert.Equal(3, pdf.AsSpan().Count("/ShadingType 3"));
        TestAssert.Contains("/Bounds [0.333333 0.666667]", pdf);
        TestAssert.Contains("/Encode [0 1 0 1 0 1]", pdf);
        TestAssert.Contains("/Encode [0 1 1 0 0 1]", pdf);
        TestAssert.Equal(2, pdf.AsSpan().Count("/Sh2 sh"));
    }

    public static void WritesTilingPatternResources()
    {
        var graphics = new PdfGraphicsBuilder();
        var pattern = new PdfTilingPattern(4d, 4d, 4d, 4d, null, 1, "0 0 m 4 4 l S\n", []);
        graphics.FillRectangleWithTilingPattern(10, 20, 30, 40, pattern);
        var page = new PdfPage(100, 100, graphics.ToString(), [], [], graphics.ExtGStates, graphics.Shadings, graphics.Patterns);

        string pdf = WritePdfText([page]);

        TestAssert.Contains("/Pattern << /P1 ", pdf);
        TestAssert.Contains("/PatternType 1", pdf);
        TestAssert.Contains("/PaintType 1", pdf);
        TestAssert.Contains("/TilingType 1", pdf);
        TestAssert.Contains("/BBox [0 0 4 4]", pdf);
        TestAssert.Contains("/Pattern cs /P1 scn", pdf);
        TestAssert.Contains("10 20 30 40 re f", pdf);
    }

    public static void WritesPct70WeaveBlockTilingPattern()
    {
        var graphics = new PdfGraphicsBuilder();
        var pattern = PdfTilingPattern.OfficeBitmapWeaveBlocks(47, 133, 106, 191, 191, 191);
        graphics.FillRectangleWithTilingPattern(10, 20, 30, 40, pattern);
        var page = new PdfPage(100, 100, graphics.ToString(), [], [], graphics.ExtGStates, graphics.Shadings, graphics.Patterns);

        AssertPct70WeavePaint(Encoding.Latin1.GetString(WritePdfBytes([page])));
    }

    private static void AssertPct70WeavePaint(string pdf)
    {
        var (pattern, image) = AssertImageBackedPatternPaint(pdf);
        TestAssert.Contains("/BBox [0 0 16 16]", pattern);
        TestAssert.Contains("/Matrix [0.375 0 0 0.375 0 0]", pattern);
        TestAssert.Contains("/XStep 16 /YStep 16", pattern);
        TestAssert.Contains("/Subtype /Image /Width 16 /Height 16", image);
        TestAssert.Contains("/ColorSpace /DeviceRGB", image);
        byte[] rgb = ReadFlateImagePayload(image);
        TestAssert.Equal(16 * 16 * 3, rgb.Length);

        // The banked Office tile has 192 foreground cells and 64 background cells.
        ReadOnlySpan<byte> foreground = [47, 133, 106];
        ReadOnlySpan<byte> background = [191, 191, 191];
        int foregroundCount = 0;
        for (int y = 0; y < 16; y++)
        {
            for (int x = 0; x < 16; x++)
            {
                int index = (y * 16 + x) * 3;
                bool isForeground = (((x - 4 * ((y / 2) % 2)) % 8) + 8) % 8 >= 2;
                ReadOnlySpan<byte> expected = isForeground ? foreground : background;
                TestAssert.True(rgb.AsSpan(index, 3).SequenceEqual(expected), $"Weave RGB differs at ({x}, {y}).");
                if (isForeground) foregroundCount++;
            }
        }
        TestAssert.Equal(192, foregroundCount);
    }

    public static void WritesLinkAnnotations()
    {
        var first = new PdfPage(200, 200, annotations:
            [PdfLinkAnnotation.ToUri(10, 20, 30, 40, "https://example.invalid/a?b=(c)\\d")]);
        var third = new PdfPage(200, 200, annotations:
        [
            PdfLinkAnnotation.ToDestination(15, 20, 30, 40, new PdfLinkDestination(0, null, 180, null)),
            PdfLinkAnnotation.ToUri(20, 20, 30, 40, "https://example.invalid/another")
        ]);

        string pdf = WritePdfText([first, new PdfPage(200, 200), third]);

        TestAssert.Contains("/Annots [9 0 R]", ReadObject(pdf, "3"));
        TestAssert.DoesNotContain("/Annots", ReadObject(pdf, "5"));
        TestAssert.Contains("/Annots [10 0 R 11 0 R]", ReadObject(pdf, "7"));
        string link = ReadObject(pdf, "9");
        TestAssert.Contains("/Type /Annot /Subtype /Link", link);
        TestAssert.Contains("/Rect [10 20 40 60]", link);
        TestAssert.Contains("/Border [0 0 0]", link);
        TestAssert.Contains(@"/A << /S /URI /URI (https://example.invalid/a?b=\(c\)\\d) >>", link);
        TestAssert.Contains("/Dest [3 0 R /XYZ null 180 null]", ReadObject(pdf, "10"));
        TestAssert.Contains("/URI (https://example.invalid/another)", ReadObject(pdf, "11"));
    }

    public static void LinkAnnotationFactoriesEnforceSingleTarget()
    {
        PdfLinkAnnotation uri = PdfLinkAnnotation.ToUri(1, 2, 3, 4, "https://example.invalid");
        TestAssert.Equal("https://example.invalid", uri.Uri);
        TestAssert.Equal<PdfLinkDestination?>(null, uri.Destination);

        var expected = new PdfLinkDestination(0, null, 180, null);
        PdfLinkAnnotation destination = PdfLinkAnnotation.ToDestination(1, 2, 3, 4, expected);
        TestAssert.Equal<PdfLinkDestination?>(expected, destination.Destination);
        TestAssert.Equal<string?>(null, destination.Uri);

        TestAssert.Throws<ArgumentException>(() => PdfLinkAnnotation.ToUri(1, 2, 3, 4, string.Empty));
        var targetlessPage = new PdfPage(200, 200, annotations: [default]);
        var error = TestAssert.Throws<InvalidOperationException>(() => WritePdfText([targetlessPage]));
        TestAssert.Contains("must have either a URI target or an internal destination target", error.Message);
    }

    public static void WritesInternalLinkDestinations()
    {
        var firstPage = new PdfPage(
            200,
            200,
            string.Empty,
            [],
            [],
            [],
            [],
            [],
            [PdfLinkAnnotation.ToDestination(10, 20, 30, 40, new PdfLinkDestination(1, null, 180, null))]);
        var secondPage = new PdfPage(200, 200);

        AssertInternalDestinationOnFirstPage(WritePdfText([firstPage, secondPage]));
    }

    private static void AssertInternalDestinationOnFirstPage(string pdf)
    {
        var pages = Regex.Match(pdf, @"/Type /Pages /Count 2 /Kids \[(\d+) 0 R (\d+) 0 R\]");
        string firstPage = ReadObject(pdf, pages.Groups[1].Value);
        string secondPageNumber = pages.Groups[2].Value;
        string secondPage = ReadObject(pdf, secondPageNumber);
        TestAssert.Contains("/Type /Page ", firstPage);
        TestAssert.Contains("/Type /Page ", secondPage);
        TestAssert.DoesNotContain("/Annots", secondPage);
        var annotations = Regex.Match(firstPage, @"/Annots \[(\d+) 0 R\]");
        string link = ReadObject(pdf, annotations.Groups[1].Value);
        TestAssert.Contains("/Type /Annot /Subtype /Link", link);
        TestAssert.Contains("/Rect [10 20 40 60]", link);
        TestAssert.Contains($"/Dest [{secondPageNumber} 0 R /XYZ null 180 null]", link);
        TestAssert.DoesNotContain("/S /URI", link);
    }

    public static void WritesImageBackedTilingPatternResources()
    {
        var graphics = new PdfGraphicsBuilder();
        var pattern = PdfTilingPattern.OfficeBitmapStripeLines(PdfStripePatternKind.UpDiagonal, thin: false, 47, 133, 106, 191, 191, 191);
        graphics.FillRectangleWithTilingPattern(10, 20, 30, 40, pattern);
        var page = new PdfPage(100, 100, graphics.ToString(), [], [], graphics.ExtGStates, graphics.Shadings, graphics.Patterns);

        AssertImageBackedPatternPaint(WritePdfText([page]));
    }

    private static (string Pattern, string Image) AssertImageBackedPatternPaint(string pdf)
    {
        var pages = Regex.Match(pdf, @"/Type /Pages /Count 1 /Kids \[(\d+) 0 R\]");
        string page = ReadObject(pdf, pages.Groups[1].Value);
        var contents = Regex.Match(page, @"/Contents (\d+) 0 R");
        string paint = ReadObject(pdf, contents.Groups[1].Value);
        TestAssert.True(Regex.IsMatch(paint, @"(?m)^/Pattern cs /P1 scn\r?\n10 20 30 40 re f\r?$"),
            "The page must fill the authored rectangle with its tiling pattern.");
        var patterns = Regex.Match(page, @"/Pattern << /P1 (\d+) 0 R >>");
        string pattern = ReadObject(pdf, patterns.Groups[1].Value);
        TestAssert.Contains("/PatternType 1", pattern);
        TestAssert.Contains("/TilingType 2", pattern);
        var images = Regex.Match(pattern, @"/Resources << /XObject << /ImPattern (\d+) 0 R >> >>");
        string image = ReadObject(pdf, images.Groups[1].Value);
        TestAssert.Contains("/Subtype /Image", image);
        TestAssert.Contains("q 16 0 0 16 0 0 cm /ImPattern Do Q", pattern);
        return (pattern, image);
    }

    public static void WritesJpegImageColorSpaceFromFrameMetadata()
    {
        foreach (var (components, colorSpace, interpolate) in new[]
        {
            (1, "/DeviceGray", false), (3, "/DeviceRGB", true), (4, "/DeviceCMYK", false)
        })
        {
            PdfImageXObject image = PdfImageXObject.Jpeg(1, 1, [0xFF, 0xD8, 0xFF, 0xD9], components, bitsPerComponent: 8);
            var page = new PdfPage(100, 100, string.Empty, [], [new PdfImageResource("Im1", image)]);
            string pdf = WritePdfText([page]);

            TestAssert.Contains("/Subtype /Image", pdf);
            TestAssert.Contains($"/ColorSpace {colorSpace}", pdf);
            TestAssert.Contains("/BitsPerComponent 8", pdf);
            TestAssert.Contains("/Filter /DCTDecode", pdf);
            TestAssert.Equal(interpolate, pdf.Contains("/Interpolate true", StringComparison.Ordinal));
        }
    }

    public static void WritesDistinctImageObjectsForDifferentSoftMasks()
    {
        byte[] rgb = [255, 0, 0, 0, 0, 255];
        PdfImageXObject first = PdfImageXObject.RgbPng(2, 1, rgb, [255, 64]);
        PdfImageXObject second = PdfImageXObject.RgbPng(2, 1, rgb, [64, 255]);
        var graphics = new PdfGraphicsBuilder();
        graphics.DrawImage("Im1", 10, 40, 40, 20);
        graphics.DrawImage("Im2", 55, 40, 40, 20);
        var page = new PdfPage(100, 100, graphics.ToString(), [], [
            new PdfImageResource("Im1", first),
            new PdfImageResource("Im2", second)
        ]);

        AssertPaintedImageMasks(Encoding.Latin1.GetString(WritePdfBytes([page])));
    }

    private static void AssertPaintedImageMasks(string pdf)
    {
        var pages = Regex.Match(pdf, @"/Type /Pages\b[^\r\n]*/Kids \[(\d+) 0 R\]");
        string page = ReadObject(pdf, pages.Groups[1].Value);
        string paint = ReadObject(pdf, Regex.Match(page, @"/Contents (\d+) 0 R").Groups[1].Value);
        string images = Regex.Match(page, @"/XObject << ([^>]+)>>").Groups[1].Value;

        (string Name, int X, byte[] Alpha)[] expected = [("Im1", 10, [255, 64]), ("Im2", 55, [64, 255])];
        foreach (var (name, x, alpha) in expected)
        {
            TestAssert.True(Regex.IsMatch(paint, $@"(?m)(?:^|[ ])40 0 0 20 {x} 40 cm\s+/{name} Do\b"),
                $"{name} must paint at its authored rectangle.");
            string image = ReadObject(pdf, Regex.Match(images, $@"/{name} (\d+) 0 R").Groups[1].Value);
            TestAssert.Contains("/Subtype /Image /Width 2 /Height 1", image);
            TestAssert.Contains("/ColorSpace /DeviceRGB", image);
            TestAssert.DoesNotContain("/Interpolate", image);

            string mask = ReadObject(pdf, Regex.Match(image, @"/SMask (\d+) 0 R").Groups[1].Value);
            TestAssert.Contains("/Subtype /Image /Width 2 /Height 1", mask);
            TestAssert.Contains("/ColorSpace /DeviceGray", mask);
            TestAssert.True(ReadFlateImagePayload(mask).AsSpan().SequenceEqual(alpha),
                $"{name} must own its ordered alpha samples.");
        }
    }

    internal static byte[] ReadFlateImagePayload(string image)
    {
        TestAssert.Contains("/Filter /FlateDecode", image);
        var stream = Regex.Match(image, @"/Length (\d+) >>\r?\nstream\r?\n");
        TestAssert.True(stream.Success, "The image must contain a stream with a declared length.");
        int length = int.Parse(stream.Groups[1].Value, CultureInfo.InvariantCulture);
        byte[] compressed = Encoding.Latin1.GetBytes(image.Substring(stream.Index + stream.Length, length));
        return TestFixtures.InflateZlib(compressed);
    }

    public static void WritesStitchedAxialShadingFunctionForMultipleStops()
    {
        var graphics = new PdfGraphicsBuilder();
        graphics.PaintAxialShading(0, 0, 100, 0, [
            new PdfShadingStop(0d, 255, 0, 0),
            new PdfShadingStop(0.5d, 0, 255, 0),
            new PdfShadingStop(1d, 0, 0, 255)
        ]);
        var page = new PdfPage(100, 100, graphics.ToString(), [], [], graphics.ExtGStates, graphics.Shadings);

        string pdf = WritePdfText([page]);

        TestAssert.Contains("/FunctionType 3", pdf);
        TestAssert.Contains("/Bounds [0.5]", pdf);
        TestAssert.Contains("/Encode [0 1 0 1]", pdf);
        TestAssert.Contains("/C0 [1 0 0]", pdf);
        TestAssert.Contains("/C1 [0 1 0]", pdf);
        TestAssert.Contains("/C1 [0 0 1]", pdf);
    }

    public static void WritesSubsetBaseFontWithSixLetterTagAndPlus()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        OpenTypeFont font = OpenTypeFont.Load(File.ReadAllBytes(arial));
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(font, "Az".Select(c => (int)c), CancellationToken.None);
        var page = new PdfPage(200, 200, string.Empty, [new PdfFontResource("F1", embedded)]);

        string pdf = WritePdfText(new[] { page });

        TestAssert.True(embedded.BaseFontName.Length >= 8, "Expected subset BaseFont name to carry a tag prefix.");
        TestAssert.True(embedded.BaseFontName[6] == '+', "Expected six-letter tag followed by plus, got: " + embedded.BaseFontName);
        for (int i = 0; i < 6; i++)
        {
            TestAssert.True(embedded.BaseFontName[i] >= 'A' && embedded.BaseFontName[i] <= 'Z', "Expected uppercase tag letters, got: " + embedded.BaseFontName);
        }

        TestAssert.Contains("/BaseFont /" + embedded.BaseFontName, pdf);
        TestAssert.Contains("/FontName /" + embedded.BaseFontName, pdf);
    }

    public static void WritesDistinctSubsetBaseFontsForDifferentCodepointSets()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        OpenTypeFont font = OpenTypeFont.Load(File.ReadAllBytes(arial));
        PdfEmbeddedFont first = PdfEmbeddedFont.Create(font, "ABC".Select(c => (int)c), CancellationToken.None);
        PdfEmbeddedFont second = PdfEmbeddedFont.Create(font, "XYZ".Select(c => (int)c), CancellationToken.None);
        var firstPage = new PdfPage(200, 200, string.Empty, [new PdfFontResource("F1", first)]);
        var secondPage = new PdfPage(200, 200, string.Empty, [new PdfFontResource("F1", second)]);

        string pdf = WritePdfText(new[] { firstPage, secondPage });

        TestAssert.True(first.BaseFontName != second.BaseFontName, "Differing subsets must have distinct BaseFont names.");
        TestAssert.Contains("/BaseFont /" + first.BaseFontName, pdf);
        TestAssert.Contains("/BaseFont /" + second.BaseFontName, pdf);
    }

    public static void WritesFontFile2WithDecodedLength()
    {
        OpenTypeFont font = TestFontBuilder.LoadTestFont();
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(font, "Az".Select(c => (int)c), CancellationToken.None);
        var page = new PdfPage(200, 200, string.Empty, [new PdfFontResource("F1", embedded)]);

        string pdf = WritePdfText(new[] { page });

        TestAssert.Contains("/FontFile2", pdf);
        TestAssert.Contains("/Length1 " + embedded.FontProgramBytes.Length.ToString(System.Globalization.CultureInfo.InvariantCulture), pdf);
    }

    public static void WritesCMapBatchesWithinOneHundredMappings()
    {
        OpenTypeFont font = TestFontBuilder.LoadTestFont();
        int[] codePoints = Enumerable.Range(0x20, 300).ToArray();
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(font, codePoints, CancellationToken.None);
        var page = new PdfPage(200, 200, string.Empty, [new PdfFontResource("F1", embedded)]);

        string pdf = WritePdfText(new[] { page });
        string cmap = ReadToUnicodeCMap(embedded);
        TestAssert.True(embedded.UnicodeByCid.Count > 100, "Expected large probe to exceed one CMap block.");
        foreach (string line in cmap.Split('\n'))
        {
            string trimmed = line.Trim();
            if (trimmed.EndsWith("beginbfchar", StringComparison.Ordinal))
            {
                string countText = trimmed.Substring(0, trimmed.Length - "beginbfchar".Length).Trim();
                int count = int.Parse(countText, System.Globalization.CultureInfo.InvariantCulture);
                TestAssert.True(count >= 1 && count <= 100, "Each bfchar block must hold 1..100 mappings.");
            }
        }

        TestAssert.Contains("beginbfchar", pdf);
    }
    public static void RejectsNonFinitePdfNumbers()
    {
        TestAssert.Throws<ArgumentOutOfRangeException>(() => PdfDocumentWriter.FormatNumber(double.NaN));
        TestAssert.Throws<ArgumentOutOfRangeException>(() => PdfDocumentWriter.FormatNumber(double.PositiveInfinity));
        TestAssert.Throws<ArgumentOutOfRangeException>(() => PdfDocumentWriter.FormatNumber(double.NegativeInfinity));
        TestAssert.Equal("1.5", PdfDocumentWriter.FormatNumber(1.5));
    }

    public static void RejectsInvalidPageDimensions()
    {
        TestAssert.Throws<ArgumentOutOfRangeException>(() => WritePdfBytes(new[] { new PdfPage(double.NaN, 100) }));
        TestAssert.Throws<ArgumentOutOfRangeException>(() => WritePdfBytes(new[] { new PdfPage(100, double.PositiveInfinity) }));
        TestAssert.Throws<ArgumentOutOfRangeException>(() => WritePdfBytes(new[] { new PdfPage(0, 100) }));
        TestAssert.Throws<ArgumentOutOfRangeException>(() => WritePdfBytes(new[] { new PdfPage(100, -5) }));
    }

    public static void PercentEncodesNonAsciiLinkUris()
    {
        var page = new PdfPage(200, 200, string.Empty, [], [], [], [], [], [PdfLinkAnnotation.ToUri(10, 20, 30, 40, "https://example.invalid/caf\u00e9?q=a b")]);
        string pdf = WritePdfText([page]);

        TestAssert.Contains("/URI (https://example.invalid/caf%C3%A9?q=a%20b)", pdf);
    }

    public static void OmitsDocumentInfoWithoutCreationDate()
    {
        string pdf = WritePdfText([new PdfPage(200, 200)]);

        TestAssert.DoesNotContain("/Info", pdf);
    }

    public static void RecordsFixedCreationDateInDocumentInfo()
    {
        var date = new DateTimeOffset(2026, 9, 9, 12, 30, 0, TimeSpan.FromHours(2));
        string first = WritePdfText([new PdfPage(200, 200)], date);
        string second = WritePdfText([new PdfPage(200, 200)], date);

        TestAssert.Contains("/Info", first);
        TestAssert.Contains("/CreationDate (D:20260909123000+02\u002700\u0027)", first);
        TestAssert.Contains("/Producer (Lokad.OoxPdf", first);
        TestAssert.Equal(first, second);
    }

    public static void DistinctCreationDatesProduceDistinctOutput()
    {
        var firstDate = new DateTimeOffset(2026, 9, 9, 12, 30, 0, TimeSpan.Zero);
        var secondDate = new DateTimeOffset(2026, 9, 10, 12, 30, 0, TimeSpan.Zero);
        string first = WritePdfText([new PdfPage(200, 200)], firstDate);
        string second = WritePdfText([new PdfPage(200, 200)], secondDate);

        TestAssert.True(!first.Equals(second, StringComparison.Ordinal), "Different creation dates must produce different bytes.");
    }

    public static void RejectsDuplicateFontResourceNames()
    {
        PdfEmbeddedFont first = PdfEmbeddedFont.Create(TestFontBuilder.LoadTestFont(), new[] { 65 }, CancellationToken.None);
        PdfEmbeddedFont second = PdfEmbeddedFont.Create(TestFontBuilder.LoadTestFont(), new[] { 66 }, CancellationToken.None);
        var page = new PdfPage(200, 200, string.Empty, [new PdfFontResource("F1", first), new PdfFontResource("F1", second)]);
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([page]));
    }

    public static void RejectsDanglingFontReference()
    {
        var page = new PdfPage(200, 200, "BT /F9 12 Tf <0041> Tj ET\n");
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([page]));
    }

    public static void RejectsDanglingImageReference()
    {
        var page = new PdfPage(200, 200, "q 10 0 0 10 0 0 cm /Im9 Do Q\n");
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([page]));
    }

    public static void RejectsDanglingGraphicsStateReference()
    {
        var page = new PdfPage(200, 200, "/GS9 gs\n");
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([page]));
    }

    public static void RejectsDanglingShadingReference()
    {
        var page = new PdfPage(200, 200, "/Sh9 sh\n");
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([page]));
    }

    public static void RejectsDanglingPatternReference()
    {
        var page = new PdfPage(200, 200, "/Pattern cs /P9 scn\n");
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([page]));
    }

    public static void RejectsUnbalancedGraphicsState()
    {
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([new PdfPage(200, 200, "q q Q\n")]));
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([new PdfPage(200, 200, "Q\n")]));
    }

    public static void RejectsUnbalancedTextState()
    {
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([new PdfPage(200, 200, "BT <0041> Tj\n")]));
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([new PdfPage(200, 200, "ET\n")]));
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([new PdfPage(200, 200, "BT BT <0041> Tj ET ET\n")]));
    }

    public static void AcceptsBalancedContentWithAllResourceKinds()
    {
        PdfEmbeddedFont font = PdfEmbeddedFont.Create(TestFontBuilder.LoadTestFont(), new[] { 65 }, CancellationToken.None);
        PdfImageXObject image = PdfImageXObject.RgbPng(1, 1, [0, 0, 0], null);
        var graphics = new PdfGraphicsBuilder();
        graphics.SetAlpha(0.5d, 1d);
        graphics.DrawGlyphText("F1", 12, 20, 30, 0, 0, 0, "0041", false, 0d, 0, 0, 0, 0, 0d);
        graphics.DrawImage("Im1", 0, 0, 10, 10);
        graphics.PaintAxialShading(0, 0, 10, 0, [new(0d, 255, 0, 0), new(1d, 0, 0, 255)]);
        graphics.PaintShading(new PdfRadialShading([new(0d, 255, 0, 0), new(1d, 0, 0, 255)], 3, reflect: true));
        var pattern = new PdfTilingPattern(4d, 4d, 4d, 4d, null, 1, "0 0 m 4 4 l S\n", []);
        graphics.FillRectangleWithTilingPattern(0, 0, 10, 10, pattern);
        var page = new PdfPage(
            200,
            200,
            graphics.ToString(),
            [new PdfFontResource("F1", font)],
            [new PdfImageResource("Im1", image)],
            graphics.ExtGStates,
            graphics.Shadings,
            graphics.Patterns);
        string pdf = WritePdfText([page]);
        TestAssert.Contains("<0041> Tj", pdf);
        TestAssert.Contains("/Im1 Do", pdf);
        TestAssert.Contains("/Sh1 sh", pdf);
        TestAssert.Contains("/Pattern cs /P1 scn", pdf);
    }

    public static void RejectsDanglingPatternImageReference()
    {
        var pattern = new PdfTilingPattern(4, 4, 4, 4, null, 1, "q /ImMissing Do Q\n", []);
        var page = new PdfPage(200, 200, "/Pattern cs /P1 scn\n", [], [], [], [], [new PdfTilingPatternResource("P1", pattern)]);
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([page]));
    }

    public static void RejectsUnbalancedPatternGraphicsState()
    {
        var pattern = new PdfTilingPattern(4, 4, 4, 4, null, 1, "q q Q\n", []);
        var page = new PdfPage(200, 200, "/Pattern cs /P1 scn\n", [], [], [], [], [new PdfTilingPatternResource("P1", pattern)]);
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([page]));
    }

    public static void AcceptsPatternWithMatchingImages()
    {
        PdfImageXObject image = PdfImageXObject.RgbPng(1, 1, [0, 0, 0], null);
        var pattern = new PdfTilingPattern(4, 4, 4, 4, null, 2, "q 1 0 0 1 0 0 cm /Im1 Do Q\n", [new PdfImageResource("Im1", image)]);
        var page = new PdfPage(200, 200, "/Pattern cs /P1 scn\n", [], [], [], [], [new PdfTilingPatternResource("P1", pattern)]);
        string pdf = WritePdfText([page]);
        TestAssert.Contains("/Im1 Do", pdf);
    }

    public static void RejectsDuplicatePatternImageResourceNamesBeforeWriting()
    {
        PdfImageXObject red = PdfImageXObject.RgbPng(1, 1, [255, 0, 0], null);
        PdfImageXObject blue = PdfImageXObject.RgbPng(1, 1, [0, 0, 255], null);
        foreach (string secondName in new[] { "Tile-1", "Tile_1" })
        {
            var pattern = new PdfTilingPattern(4, 4, 4, 4, null, 2, "q 1 0 0 1 0 0 cm /Tile-1 Do Q\n",
                [new PdfImageResource("Tile-1", red), new PdfImageResource(secondName, blue)]);
            var page = new PdfPage(200, 200, "/Pattern cs /P1 scn\n",
                patterns: [new PdfTilingPatternResource("P1", pattern)]);
            using var output = new MemoryStream();
            InvalidDataException error = TestAssert.Throws<InvalidDataException>(() =>
                PdfDocumentWriter.WriteStagedAsync(output, new[] { page }.ToAsyncEnumerable(), new OoxConversionLimits(),
                    diagnosticSink: null, CancellationToken.None).GetAwaiter().GetResult());
            TestAssert.Contains("duplicate pattern XObject resource name 'Tile-1'", error.Message);
            TestAssert.Equal(0L, output.Length);
        }
    }

    public static void RejectsNonAsciiPageContent()
    {
        var page = new PdfPage(200, 200, "q Q\n% caf\u00e9\n");
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([page]));
    }

    public static void RejectsNonAsciiPatternContent()
    {
        var pattern = new PdfTilingPattern(4, 4, 4, 4, null, 1, "q Q\n% caf\u00e9\n", []);
        var page = new PdfPage(200, 200, "/Pattern cs /P1 scn\n", [], [], [], [], [new PdfTilingPatternResource("P1", pattern)]);
        TestAssert.Throws<InvalidDataException>(() => WritePdfBytes([page]));
    }

    public static void PdfCrossReferencesAndStreamLengthsMatchFileContents()
    {
        var creationDate = new DateTimeOffset(2026, 5, 4, 12, 0, 0, TimeSpan.Zero);
        byte[] pdf = WritePdfBytes(RichAuditDocument(), creationDate);
        AssertCrossReferences(pdf);
        AssertStreamLengths(pdf);
    }

    private static void AssertCrossReferences(byte[] pdf)
    {
        TestAssert.True(StartsWithBytes(pdf, 0, "%PDF-1.7\n"), "File header must declare PDF 1.7.");
        TestAssert.True(EndsWithBytes(pdf, "%%EOF\n"), "File must end with %%EOF.");

        int startxrefMarker = LastIndexOfBytes(pdf, "startxref\n");
        TestAssert.True(startxrefMarker >= 0, "File must contain a startxref marker.");
        int offsetLineStart = startxrefMarker + "startxref\n".Length;
        int offsetLineEnd = IndexOfByte(pdf, 10, offsetLineStart);
        long xrefOffset = ParseDecimalLong(pdf, offsetLineStart, offsetLineEnd);

        int position = checked((int)xrefOffset);
        TestAssert.Equal("xref", ReadAsciiLine(pdf, ref position));
        string subsection = ReadAsciiLine(pdf, ref position);
        TestAssert.True(subsection.StartsWith("0 ", StringComparison.Ordinal), "Cross-reference table must declare a single subsection starting at object 0.");
        int entryCount = int.Parse(subsection.Substring(2), System.Globalization.CultureInfo.InvariantCulture);
        TestAssert.True(entryCount >= 2, "Cross-reference table must describe at least the catalog and pages.");
        TestAssert.Equal("0000000000 65535 f ", ReadAsciiLine(pdf, ref position));
        var offsets = new long[entryCount - 1];
        for (int i = 0; i < offsets.Length; i++)
        {
            string entry = ReadAsciiLine(pdf, ref position);
            TestAssert.Equal(19, entry.Length);
            TestAssert.True(entry.EndsWith(" 00000 n ", StringComparison.Ordinal), "Cross-reference entries must be uncompressed single-generation entries.");
            offsets[i] = ParseDecimalLong(pdf, position - 20, position - 10);
        }

        for (int i = 0; i < offsets.Length; i++)
        {
            string header = (i + 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + " 0 obj";
            for (int j = 0; j < header.Length; j++)
            {
                TestAssert.Equal((byte)header[j], pdf[offsets[i] + j]);
            }
        }

        TestAssert.Equal("trailer", ReadAsciiLine(pdf, ref position));
        string trailerDict = ReadAsciiLine(pdf, ref position);
        TestAssert.True(trailerDict.Contains("/Size " + entryCount.ToString(System.Globalization.CultureInfo.InvariantCulture), StringComparison.Ordinal), "Trailer Size must agree with the cross-reference table.");
        TestAssert.True(trailerDict.Contains("/Root 1 0 R", StringComparison.Ordinal), "Trailer must reference the catalog.");
        TestAssert.True(trailerDict.Contains("/Info " + (entryCount - 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + " 0 R", StringComparison.Ordinal), "Trailer must reference the document information dictionary.");
        TestAssert.Equal("startxref", ReadAsciiLine(pdf, ref position));
        TestAssert.Equal(xrefOffset, ParseDecimalLong(pdf, position, IndexOfByte(pdf, 10, position)));
    }

    private static void AssertStreamLengths(byte[] pdf)
    {
        int validatedStreams = 0;
        int searchFrom = 0;
        while (true)
        {
            int lengthAt = IndexOfBytes(pdf, "/Length ", searchFrom);
            if (lengthAt < 0)
            {
                break;
            }

            int valueStart = lengthAt + "/Length ".Length;
            int valueEnd = valueStart;
            while (valueEnd < pdf.Length && pdf[valueEnd] >= 48 && pdf[valueEnd] <= 57)
            {
                valueEnd++;
            }

            long length = ParseDecimalLong(pdf, valueStart, valueEnd);
            int streamMarker = IndexOfBytes(pdf, "stream\n", valueEnd);
            TestAssert.True(streamMarker >= 0, "Every Length declaration must be followed by a stream payload.");
            long payloadStart = (long)streamMarker + "stream\n".Length;
            long payloadEnd = payloadStart + length;
            TestAssert.True(payloadEnd <= pdf.Length, "Stream payload must fit inside the file.");
            int trailerAt = checked((int)payloadEnd);
            if (trailerAt < pdf.Length && pdf[trailerAt] == 13)
            {
                trailerAt++;
            }

            if (trailerAt < pdf.Length && pdf[trailerAt] == 10)
            {
                trailerAt++;
            }

            TestAssert.True(StartsWithBytes(pdf, trailerAt, "endstream"), "Stream payload must be followed by endstream.");
            validatedStreams++;
            searchFrom = trailerAt + "endstream".Length;
        }

        TestAssert.Equal(7, validatedStreams);
        // Two page contents (the blank page still gets an empty stream), font program, ToUnicode map, image, soft mask, tiling pattern.
    }

    private static IReadOnlyList<PdfPage> RichAuditDocument()
    {
        OpenTypeFont font = TestFontBuilder.LoadTestFont();
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(font, TestFontBuilder.AllCodePoints(), CancellationToken.None);
        byte[] rgb = [255, 0, 0, 0, 0, 255];
        PdfImageXObject image = PdfImageXObject.RgbPng(2, 1, rgb, [255, 64]);
        var graphics = new PdfGraphicsBuilder();
        graphics.DrawGlyphText("F1", 12, 20, 30, 0, 0, 0, "0041", false, 0d, 0, 0, 0, 0, 0d);
        graphics.DrawImage("Im1", 0, 0, 10, 10);
        graphics.PaintAxialShading(0, 0, 10, 0, [new(0d, 255, 0, 0), new(1d, 0, 0, 255)]);
        var pattern = new PdfTilingPattern(4d, 4d, 4d, 4d, null, 1, "0 0 m 4 4 l S\n", []);
        graphics.FillRectangleWithTilingPattern(0, 0, 10, 10, pattern);
        var first = new PdfPage(
            200,
            200,
            graphics.ToString(),
            [new PdfFontResource("F1", embedded)],
            [new PdfImageResource("Im1", image)],
            graphics.ExtGStates,
            graphics.Shadings,
            graphics.Patterns,
            [PdfLinkAnnotation.ToUri(10, 20, 30, 40, "https://example.invalid/")]);
        return [first, new PdfPage(100, 100)];
    }

    private static bool StartsWithBytes(byte[] pdf, int position, string text)
    {
        if (position < 0 || position + text.Length > pdf.Length)
        {
            return false;
        }

        for (int i = 0; i < text.Length; i++)
        {
            if (pdf[position + i] != (byte)text[i])
            {
                return false;
            }
        }

        return true;
    }

    private static bool EndsWithBytes(byte[] pdf, string text)
    {
        return StartsWithBytes(pdf, pdf.Length - text.Length, text);
    }

    private static int IndexOfBytes(byte[] pdf, string text, int start)
    {
        for (int i = start; i + text.Length <= pdf.Length; i++)
        {
            bool match = true;
            for (int j = 0; j < text.Length; j++)
            {
                if (pdf[i + j] != (byte)text[j])
                {
                    match = false;
                    break;
                }
            }

            if (match)
            {
                return i;
            }
        }

        return -1;
    }

    private static int LastIndexOfBytes(byte[] pdf, string text)
    {
        for (int i = pdf.Length - text.Length; i >= 0; i--)
        {
            bool match = true;
            for (int j = 0; j < text.Length; j++)
            {
                if (pdf[i + j] != (byte)text[j])
                {
                    match = false;
                    break;
                }
            }

            if (match)
            {
                return i;
            }
        }

        return -1;
    }

    private static int IndexOfByte(byte[] pdf, int value, int start)
    {
        for (int i = start; i < pdf.Length; i++)
        {
            if (pdf[i] == value)
            {
                return i;
            }
        }

        return -1;
    }

    private static long ParseDecimalLong(byte[] pdf, int start, int end)
    {
        long value = 0;
        for (int i = start; i < end; i++)
        {
            TestAssert.True(pdf[i] >= 48 && pdf[i] <= 57, "Expected ASCII digits while parsing a cross-reference value.");
            value = checked(value * 10 + (pdf[i] - 48));
        }

        return value;
    }

    private static string ReadAsciiLine(byte[] pdf, ref int position)
    {
        int end = IndexOfByte(pdf, 10, position);
        TestAssert.True(end >= 0, "Unexpected end of file while reading a cross-reference line.");
        var chars = new char[end - position];
        for (int i = 0; i < chars.Length; i++)
        {
            chars[i] = (char)pdf[position + i];
        }

        position = end + 1;
        return new string(chars);
    }

    private static string WritePdfText(IReadOnlyList<PdfPage> pages)
    {
        return WritePdfText(pages, null);
    }

    private static string WritePdfText(IReadOnlyList<PdfPage> pages, DateTimeOffset? creationDate)
    {
        return Encoding.ASCII.GetString(WritePdfBytes(pages, creationDate));
    }

    private static byte[] WritePdfBytes(IReadOnlyList<PdfPage> pages)
    {
        return WritePdfBytes(pages, null);
    }

    public static void TruncatedContentMarkRewindsPaintAndResources()
    {
        var graphics = new PdfGraphicsBuilder();
        PdfShadingStop[] stops = [new(0d, 255, 0, 0), new(1d, 0, 0, 255)];
        var retainedShading = new PdfAxialShading(0, 0, 40, 40, stops);
        var discardedShading = new PdfRadialShading(stops);
        var retainedPattern = new PdfTilingPattern(8d, 8d, 8d, 8d, null, 1, "0 0 m 8 8 l S\n", []);
        var discardedPattern = new PdfTilingPattern(4d, 4d, 4d, 4d, null, 1, "0 0 m 4 4 l S\n", []);
        graphics.SetFillRgb(255, 0, 0);
        graphics.FillRectangle(10, 20, 30, 40);
        graphics.SetAlpha(0.25d, 0.75d);
        graphics.PaintShading(retainedShading);
        graphics.FillRectangleWithTilingPattern(1, 2, 3, 4, retainedPattern);
        string before = graphics.ToString();
        PdfGraphicsBuilder.ContentMark mark = graphics.MarkContent();

        graphics.SetFillRgb(0, 0, 255);
        graphics.FillRectangle(50, 60, 70, 80);
        graphics.SaveState();
        graphics.SetAlpha(0.5d, 0.5d);
        graphics.PaintAxialShading(0, 0, 100, 100, stops);
        graphics.PaintShading(discardedShading);
        graphics.FillRectangleWithTilingPattern(1, 2, 3, 4, discardedPattern);
        TestAssert.Equal(3, graphics.Shadings.Count);

        graphics.TruncateContent(mark);

        string content = graphics.ToString();
        TestAssert.Equal(before, content);
        TestAssert.Contains("1 0 0 rg", content);
        TestAssert.Contains("10 20 30 40 re f", content);
        TestAssert.DoesNotContain("0 0 1 rg", content);
        TestAssert.DoesNotContain("50 60 70 80 re f", content);
        TestAssert.Equal(0, graphics.StateDepth);

        graphics.SetAlpha(0.25d, 0.75d);
        graphics.PaintShading(retainedShading);
        graphics.FillRectangleWithTilingPattern(1, 2, 3, 4, retainedPattern);
        TestAssert.Equal("GS25000F75000S", graphics.ExtGStates.Single().ResourceName);
        TestAssert.Equal("Sh1", graphics.Shadings.Single().ResourceName);
        TestAssert.Equal("P1", graphics.Patterns.Single().ResourceName);

        graphics.SetAlpha(0.5d, 0.5d);
        graphics.PaintShading(discardedShading);
        graphics.FillRectangleWithTilingPattern(1, 2, 3, 4, discardedPattern);
        TestAssert.Equal(2, graphics.ExtGStates.Count);
        TestAssert.Equal(2, graphics.Shadings.Count);
        TestAssert.Equal(2, graphics.Patterns.Count);
        TestAssert.Equal("GS50000F50000S", graphics.ExtGStates[1].ResourceName);
        TestAssert.Equal("Sh2", graphics.Shadings[1].ResourceName);
        TestAssert.Equal("P2", graphics.Patterns[1].ResourceName);
        var page = new PdfPage(100d, 100d, graphics.ToString(), extGStates: graphics.ExtGStates, shadings: graphics.Shadings,
            patterns: graphics.Patterns);
        string pdf = WritePdfText([page]);
        TestAssert.Contains("/Sh2 sh", pdf);
        TestAssert.Contains("/Pattern cs /P2 scn", pdf);
    }

    public static void TruncatedContentMarksNestAcrossNodes()
    {
        var graphics = new PdfGraphicsBuilder();
        graphics.DrawFallbackText("F1", 12d, 0, 0, 0, [new(10d, 20d, 65)]);
        graphics.SetFillRgb(255, 0, 0);
        graphics.FillRectangle(10, 20, 30, 40);
        PdfGraphicsBuilder.ContentMark first = graphics.MarkContent();
        graphics.DrawFallbackText("F2", 12d, 0, 0, 0, [new(30d, 20d, 66)]);
        graphics.SetFillRgb(0, 1, 0);
        graphics.FillRectangle(50, 60, 70, 80);
        PdfGraphicsBuilder.ContentMark second = graphics.MarkContent();
        graphics.DrawFallbackText("F1", 12d, 0, 0, 0, [new(50d, 20d, 67)]);
        graphics.DrawFallbackText("F3", 12d, 0, 0, 0, [new(70d, 20d, 68)]);
        graphics.SetFillRgb(0, 0, 255);
        graphics.FillRectangle(90, 100, 110, 120);

        graphics.TruncateContent(second);
        TestAssert.True(graphics.UsedFontResourceNames.SetEquals(["F1", "F2"]), "Nested rollback must retain earlier font uses.");
        string middle = graphics.ToString();
        TestAssert.Contains("10 20 30 40 re f", middle);
        TestAssert.Contains("50 60 70 80 re f", middle);
        TestAssert.DoesNotContain("90 100 110 120 re f", middle);

        graphics.TruncateContent(first);
        TestAssert.True(graphics.UsedFontResourceNames.SetEquals(["F1"]), "Rollback must remove fonts first used by discarded content.");
        graphics.DrawFallbackText("F2", 12d, 0, 0, 0, [new(30d, 20d, 66)]);
        TestAssert.True(graphics.UsedFontResourceNames.SetEquals(["F1", "F2"]), "A discarded font can be registered again.");
        string rolledBack = graphics.ToString();
        TestAssert.Contains("10 20 30 40 re f", rolledBack);
        TestAssert.DoesNotContain("50 60 70 80 re f", rolledBack);
    }

    private static byte[] WritePdfBytes(IReadOnlyList<PdfPage> pages, DateTimeOffset? creationDate)
    {
        using var stream = new MemoryStream();
        PdfDocumentWriter.WriteStagedAsync(stream, AsyncEnumerable.ToAsyncEnumerable<PdfPage>(pages), new OoxConversionLimits(), diagnosticSink: null, CancellationToken.None, creationDate, temporaryStorage: new OoxPdfFileTemporaryStorage(Path.GetTempPath())).GetAwaiter().GetResult();
        return stream.ToArray();
    }


    public static void DrawGlyphTextEmitsQuarterTurnTextMatrices()
    {
        TestAssert.Contains("1 0 0 1 100 200 Tm", DrawGlyphTextContent(0));
        TestAssert.Contains("0 -1 1 0 100 200 Tm", DrawGlyphTextContent(1));
        TestAssert.Contains("-1 0 0 -1 100 200 Tm", DrawGlyphTextContent(2));
        TestAssert.Contains("0 1 -1 0 100 200 Tm", DrawGlyphTextContent(3));
        TestAssert.Contains("1 0 0 1 100 200 Tm", DrawGlyphTextContent(4));
        TestAssert.Contains("0 -1 1 0 100 200 Tm", DrawGlyphTextContent(-3));

        static string DrawGlyphTextContent(int quarterTurns)
        {
            var graphics = new PdfGraphicsBuilder();
            graphics.DrawGlyphText("F1", 24d, 100d, 200d, 0, 0, 0, "0041", false, 0d, 0, 0, 0, 0, 0d, quarterTurns);
            return graphics.ToString();
        }
    }

    // RV19: emitting from a disposed staged document must fail loudly instead of
    // silently reading the disposed store.
    public static void DisposedStagedDocumentCannotEmit() =>
        DisposedStagedDocumentCannotEmitAsync().GetAwaiter().GetResult();

    private static async Task DisposedStagedDocumentCannotEmitAsync()
    {
        await using PdfStagedDocument staged = await PdfDocumentWriter.ProduceStagedPagesAsync(AsyncEnumerable.ToAsyncEnumerable<PdfPage>(
            [new PdfPage(612d, 792d, "0 g")]), new OoxConversionLimits(),
            diagnosticSink: null,
            CancellationToken.None, temporaryStorage: new OoxPdfFileTemporaryStorage(Path.GetTempPath()));
        await staged.DisposeAsync();
        using var stream = new MemoryStream();
        TestAssert.Throws<ObjectDisposedException>(() => PdfDocumentWriter.EmitStagedAsync(stream, staged, CancellationToken.None).GetAwaiter().GetResult());
        TestAssert.Equal(0L, stream.Length);
    }
}
