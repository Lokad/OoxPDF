using System.Buffers.Binary;
using System.Text;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Imaging;

namespace Lokad.OoxPdf.Tests;

internal static class ImageRecoveryTests
{
    public static void BmpHeaderErrorsUseImageRecoveryAcrossContainers()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (bool pptx in new[] { false, true })
        foreach (int dibSize in new[] { 40, int.MaxValue })
        {
            byte[] bmp = TestFixtures.CreateRgbBmp(1, 1, [10, 20, 30]);
            System.Buffers.Binary.BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(14, 4), dibSize);
            System.Buffers.Binary.BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(10, 4), -1);
            using var input = TestFixtures.CreateZipPackage(PictureEntries(pptx, "", bmp, "bmp"));
            using var output = new MemoryStream();
            var diagnostics = new List<OoxPdfDiagnostic>();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions {
                InputKind = pptx ? OoxPdfInputKind.Pptx : OoxPdfInputKind.Docx,
                FontResolver = resolver, DiagnosticSink = diagnostics.Add
            });
            string pdf = Encoding.Latin1.GetString(output.ToArray());
            TestAssert.Contains("%PDF-", pdf);
            TestAssert.DoesNotContain("/Subtype /Image", pdf);
            TestAssert.Equal(1, diagnostics.Count(d => d.Id == "IMAGE_UNSUPPORTED_FORMAT" && d.Severity == OoxPdfSeverity.Error));
            TestAssert.True(diagnostics.All(d => d.Id != "PPTX_NODE_RENDER_FAILED"), "BMP errors must use image recovery.");
        }
    }

    public static void EmfRasterPicturesMatchOpaqueBmpAcrossContainersAndEffects()
    {
        byte[] bmp = CreateEmfControlBitmap();
        ReadOnlySpan<byte> expectedRgb = [25, 50, 200, 100, 140, 180, 25, 200, 80, 255, 125, 35];
        byte[][] emfs = [WrapBitmapInEmf(bmp), WrapBitmapInEmf(bmp, paddedRight: true)];
        foreach (byte[] emf in emfs)
        {
            using var decoded = OoxImageDecoder.DecodePixelsOwned("image/x-emf", emf);
            TestAssert.Equal(2, decoded.Width);
            TestAssert.Equal(2, decoded.Height);
            TestAssert.True(decoded.Rgb.AsSpan().SequenceEqual(expectedRgb),
                "Both bottom-up source rows must decode in visual order with the original colors.");
            TestAssert.True(decoded.Alpha is null, "The fourth BI_RGB byte is unused in an opaque raster EMF.");
        }

        foreach (var (pptx, effect) in new[] { (false, ""), (true, ""), (true, "recolor") })
        {
            var baseline = RenderRasterPicture(pptx, effect, bmp, "bmp");
            string pdf = Encoding.Latin1.GetString(baseline.Pdf);
            TestAssert.Contains("/Subtype /Image", pdf);
            TestAssert.DoesNotContain("/SMask", pdf);
            TestAssert.Equal(0, baseline.Diagnostics.Count);

            foreach (byte[] emf in emfs)
            {
                var result = RenderRasterPicture(pptx, effect, emf, "emf");
                TestAssert.Equal(0, result.Diagnostics.Count);
                TestAssert.True(baseline.Pdf.SequenceEqual(result.Pdf),
                    $"A full-frame raster EMF must retain opaque BMP paint: PPTX={pptx}, effect={effect}.");
            }
        }
    }

    public static void EmfOutsideRasterSubsetUsesImageRecovery()
    {
        byte[] bmp = CreateEmfControlBitmap();
        const int bitmapRecord = 108;
        (string Name, byte[] Emf)[] cases =
        [
            ("non-copy operation", Change((bitmapRecord + 68, 0x00660046))),
            ("cropped source", Change((16, 0), (bitmapRecord + 16, 0),
                (bitmapRecord + 32, 1), (bitmapRecord + 40, 1), (bitmapRecord + 72, 1))),
            ("translated destination", Change((8, 1), (16, 2), (bitmapRecord + 8, 1),
                (bitmapRecord + 16, 2), (bitmapRecord + 24, 1))),
            ("additional mapping record", WrapBitmapInEmf(bmp, alsoSetMapMode: true)),
            ("incorrect envelope size", Change((48, 108))),
        ];
        foreach (var (pptx, effect) in new[] { (false, ""), (true, "recolor") })
        foreach (var (name, emf) in cases)
        {
            var result = RenderRasterPicture(pptx, effect, emf, "emf");
            string pdf = Encoding.Latin1.GetString(result.Pdf);
            TestAssert.Contains("%PDF-", pdf);
            TestAssert.DoesNotContain("/Subtype /Image", pdf);
            TestAssert.Equal(1, result.Diagnostics.Count(d => d.Id == "IMAGE_UNSUPPORTED_FORMAT" && d.Severity == OoxPdfSeverity.Error));
            TestAssert.True(result.Diagnostics.All(d => d.Id != "PPTX_NODE_RENDER_FAILED"),
                $"Rejected EMF must use image recovery: {name}, PPTX={pptx}.");
        }

        byte[] Change(params (int Offset, int Value)[] fields)
        {
            byte[] emf = WrapBitmapInEmf(bmp);
            foreach (var (offset, value) in fields) WriteEmfField(emf, offset, value);
            return emf;
        }
    }

    public static void PngTransparentKeysAndEquivalentRgbaProduceIdenticalPdfAcrossContainersAndEffects()
    {
        var pairs = new[]
        {
            (Keyed: ImagingTests.BuildStoredPng(2, 1, 8, 2, 0, [0, 25, 50, 200, 0, 255, 0], transparency: [0, 0, 0, 255, 0, 0]),
             Rgba: ImagingTests.BuildStoredPng(2, 1, 8, 6, 0, [0, 25, 50, 200, 255, 0, 255, 0, 0])),
            (Keyed: ImagingTests.BuildStoredPng(2, 1, 1, 0, 0, [0, 0x40], transparency: [0, 1]),
             Rgba: ImagingTests.BuildStoredPng(2, 1, 8, 6, 0, [0, 0, 0, 0, 255, 255, 255, 255, 0]))
        };
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (pptx, effect) in new[] { (false, ""), (true, ""), (true, "crop"), (true, "recolor") })
        foreach (var pair in pairs)
        {
            byte[] Convert(byte[] image)
            {
                using var input = TestFixtures.CreateZipPackage(PictureEntries(pptx, effect, image));
                using var output = new MemoryStream();
                var diagnostics = new List<OoxPdfDiagnostic>();
                OoxPdfConverter.Convert(input, output, new OoxPdfOptions
                {
                    InputKind = pptx ? OoxPdfInputKind.Pptx : OoxPdfInputKind.Docx,
                    FontResolver = resolver, DiagnosticSink = diagnostics.Add
                });
                TestAssert.Equal(0, diagnostics.Count);
                return output.ToArray();
            }
            TestAssert.True(Convert(pair.Keyed).SequenceEqual(Convert(pair.Rgba)),
                $"Equivalent PNG transparency must preserve the PDF: PPTX={pptx}, effect={effect}.");
        }
    }

    public static void PngTruncationUsesImageErrorsAcrossContainersAndEffects()
    {
        byte[][] images =
        [
            ImagingTests.BuildStoredPng(2, 2, 8, 2, 0, [0, 10, 20, 30, 40, 50, 60, 0, 70, 80, 90, 100, 110, 120]),
            ImagingTests.BuildStoredPng(2, 2, 8, 2, 0, [0, 10, 20, 30, 40, 50, 60]),
            ImagingTests.BuildStoredPng(2, 2, 8, 2, 0, [0, 10, 20, 30, 40, 50, 60, 0, 70, 80, 90]),
            ImagingTests.BuildStoredPng(1, 1, 8, 6, 1, [0, 10, 20, 30]),
            ImagingTests.BuildStoredPng(1, 1, 8, 2, 0, [], header: []),
            ImagingTests.BuildStoredPng(1, 1, 8, 2, 0, [], header: [0, 0, 0, 1, 0, 0, 0, 1, 8]),
            ImagingTests.BuildStoredPng(1, 1, 8, 2, 0, [0, 10, 20, 30], transparency: [0, 0, 0, 0, 0])
        ];
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (pptx, effect) in new[] { (false, ""), (true, ""), (true, "crop"), (true, "recolor") })
        {
            for (int i = 0; i < images.Length; i++)
            {
                using var input = TestFixtures.CreateZipPackage(PictureEntries(pptx, effect, images[i]));
                using var output = new MemoryStream();
                var diagnostics = new List<OoxPdfDiagnostic>();
                OoxPdfConverter.Convert(input, output, new OoxPdfOptions
                {
                    InputKind = pptx ? OoxPdfInputKind.Pptx : OoxPdfInputKind.Docx,
                    FontResolver = resolver, DiagnosticSink = diagnostics.Add
                });
                string pdf = Encoding.Latin1.GetString(output.ToArray());
                TestAssert.Contains("%PDF-", pdf);
                TestAssert.Equal(i == 0 ? 0 : 1, diagnostics.Count(d => d.Id == "IMAGE_UNSUPPORTED_FORMAT" && d.Severity == OoxPdfSeverity.Error));
                TestAssert.True(diagnostics.All(d => d.Id != "PPTX_NODE_RENDER_FAILED"), "Image failures belong to image recovery, not generic node recovery.");
                if (i == 0) TestAssert.Contains("/Subtype /Image", pdf);
                else TestAssert.DoesNotContain("/Subtype /Image", pdf);
            }
        }
    }

    public static void PngImageErrorsPreserveFilePublicationOnObserverFailureAndCancellation()
    {
        byte[][] malformed =
        [
            ImagingTests.BuildStoredPng(2, 2, 8, 2, 0, [0, 10, 20, 30, 40, 50, 60]),
            ImagingTests.BuildStoredPng(1, 1, 8, 2, 0, [], header: [])
        ];
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (byte[] bad in malformed)
        {
            string input = TestFixtures.WriteTempPackage(".docx", PictureEntries(false, "", bad));
            foreach (bool cancel in new[] { false, true })
            {
                string output = Path.ChangeExtension(input, cancel ? ".cancel.pdf" : ".observer.pdf");
                File.WriteAllText(output, "previous PDF sentinel");
                using var cancellation = new CancellationTokenSource();
                var failure = new InvalidOperationException("Image observer failure.");
                var options = new OoxPdfOptions { FontResolver = resolver, DiagnosticSink = diagnostic =>
                {
                    if (diagnostic.Id != "IMAGE_UNSUPPORTED_FORMAT") return;
                    if (cancel) cancellation.Cancel();
                    else throw failure;
                } };
                if (cancel) TestAssert.Throws<OperationCanceledException>(() => OoxPdfConverter.Convert(input, output, options, cancellation.Token));
                else TestAssert.True(ReferenceEquals(failure, TestAssert.Throws<InvalidOperationException>(() => OoxPdfConverter.Convert(input, output, options))), "Preserve the original observer exception.");
                TestAssert.Equal("previous PDF sentinel", File.ReadAllText(output));
                TestAssert.Equal(0, Directory.GetFiles(Path.GetDirectoryName(output)!, Path.GetFileName(output) + ".tmp-*").Length);
            }
        }
    }

    private static byte[] CreateEmfControlBitmap() => TestFixtures.CreateRgbaBmp(2, 2,
        [25, 50, 200, 0, 100, 140, 180, 255, 25, 200, 80, 90, 255, 125, 35, 40]);

    private static (byte[] Pdf, List<OoxPdfDiagnostic> Diagnostics) RenderRasterPicture(
        bool pptx, string effect, byte[] image, string extension)
    {
        using var input = TestFixtures.CreateZipPackage(PictureEntries(pptx, effect, image, extension));
        using var output = new MemoryStream();
        var diagnostics = new List<OoxPdfDiagnostic>();
        OoxPdfConverter.Convert(input, output, new OoxPdfOptions
        {
            InputKind = pptx ? OoxPdfInputKind.Pptx : OoxPdfInputKind.Docx,
            FontResolver = new PortableRenderingTests.PinnedResolver(),
            DiagnosticSink = diagnostics.Add
        });
        return (output.ToArray(), diagnostics);
    }

    private static byte[] WrapBitmapInEmf(byte[] bmp, bool paddedRight = false, bool alsoSetMapMode = false)
    {
        const int headerSize = 108, bitmapHeaderOffset = 80, dibHeaderSize = 40, eofSize = 20;
        int width = paddedRight ? 3 : 2;
        int pixelBytes = bmp.Length - 54;
        int pixelsOffset = bitmapHeaderOffset + dibHeaderSize;
        int bitmapSize = pixelsOffset + pixelBytes;
        int bitmapRecord = headerSize + (alsoSetMapMode ? 12 : 0);
        int eof = bitmapRecord + bitmapSize;
        byte[] emf = new byte[eof + eofSize];
        WriteFields(0,
        [
            1, headerSize, // EMR_HEADER
            0, 0, width - 1, 1, // inclusive pixel bounds
            0, 0, width * 25, 50, // frame in hundredths of a millimeter
            0x464D4520, 0x00010000, emf.Length, alsoSetMapMode ? 4 : 3,
            1, 0, 0, 0, // handles, description length and offset, palette entries
            1000, 1000, 250, 250, // device pixels and millimeters
            0, 0, 0, 250000, 250000 // no pixel format or OpenGL, device micrometers
        ]);
        if (alsoSetMapMode)
            WriteFields(headerSize, [17, 12, 1]); // EMR_SETMAPMODE, MM_TEXT

        WriteFields(bitmapRecord,
        [
            81, bitmapSize, // EMR_STRETCHDIBITS
            0, 0, width - 1, 1, // inclusive pixel bounds
            0, 0, 0, 0, width, 2, // destination and source origins, source size
            bitmapHeaderOffset, dibHeaderSize, pixelsOffset, pixelBytes,
            0, 0x00CC0020, width, 2 // RGB_COLORS, SRCCOPY, destination size
        ]);
        bmp.AsSpan(14).CopyTo(emf.AsSpan(bitmapRecord + bitmapHeaderOffset));
        WriteEmfField(emf, bitmapRecord + bitmapHeaderOffset + 20, pixelBytes);

        WriteFields(eof, [14, eofSize, 0, 0, eofSize]); // EMR_EOF
        return emf;

        void WriteFields(int offset, ReadOnlySpan<int> values)
        {
            foreach (int value in values)
            {
                WriteEmfField(emf, offset, value);
                offset += sizeof(int);
            }
        }
    }

    private static void WriteEmfField(byte[] emf, int offset, int value) =>
        BinaryPrimitives.WriteInt32LittleEndian(emf.AsSpan(offset, 4), value);

    private static Dictionary<string, byte[]> PictureEntries(bool pptx, string effect, byte[] image, string extension = "png")
    {
        var entries = pptx ? JpegPassthroughTests.PptxEntries() : JpegPassthroughTests.DocxEntries();
        string contentType = extension == "emf" ? "image/x-emf" : "image/" + extension;
        foreach (string name in entries.Keys.ToArray())
        {
            string xml = Encoding.UTF8.GetString(entries[name]).Replace("image/jpeg", contentType)
                .Replace("Extension=\"jpg\"", "Extension=\"" + extension + "\"").Replace("probe.jpg", "probe." + extension);
            if (name == "ppt/slides/slide1.xml")
            {
                if (effect == "crop") xml = xml.Replace("<a:stretch>", "<a:srcRect l=\"25000\" r=\"25000\"/><a:stretch>");
                if (effect == "recolor") xml = xml.Replace("<a:blip r:embed=\"image\"/>", "<a:blip r:embed=\"image\"><a:duotone><a:srgbClr val=\"000000\"/><a:srgbClr val=\"FFFFFF\"/></a:duotone></a:blip>");
            }
            entries[name] = TestFixtures.Utf8(xml);
        }
        entries[(pptx ? "ppt" : "word") + "/media/probe." + extension] = image;
        return entries;
    }
}
