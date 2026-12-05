using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Imaging;

/// <summary>
/// Shared Office content-image decoding (D02). JPEG passes through as DCTDecode;
/// PNG, BMP and single-bitmap EMF wrappers decode to RGB(A) pixels.
/// PPTX transformations borrow decoded planes through DecodePixelsOwned. Per-format diagnostics (with
/// page/slide location and severity) and PPTX crop/recolor policy stay in the
/// renderers. Throws <see cref="InvalidDataException"/> for corrupt data and
/// <see cref="NotSupportedException"/> for unknown content types.
/// </summary>
internal static class OoxImageDecoder
{
    public static bool IsJpegContentType(string contentType) =>
        contentType.Equals("image/jpeg", StringComparison.OrdinalIgnoreCase) ||
        contentType.Equals("image/jpg", StringComparison.OrdinalIgnoreCase);

    public static bool IsPngContentType(string contentType) =>
        contentType.Equals("image/png", StringComparison.OrdinalIgnoreCase);

    public static bool IsBmpContentType(string contentType) =>
        contentType.Equals("image/bmp", StringComparison.OrdinalIgnoreCase) ||
        contentType.Equals("image/x-ms-bmp", StringComparison.OrdinalIgnoreCase);

    private static bool IsEmfContentType(string contentType) =>
        contentType.Equals("image/emf", StringComparison.OrdinalIgnoreCase) ||
        contentType.Equals("image/x-emf", StringComparison.OrdinalIgnoreCase);

    public static bool CanDecodePixels(string contentType, ReadOnlySpan<byte> bytes) =>
        IsJpegContentType(contentType) || IsPngContentType(contentType) || IsBmpContentType(contentType) ||
        IsEmfContentType(contentType) && EmfRasterImage.TryReadDib(bytes, out _, out _);

    public static PdfImageXObject Decode(string contentType, byte[] bytes, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (IsJpegContentType(contentType))
        {
            return CreateJpegPassthrough(bytes, JpegInfo.Read(bytes));
        }

        using DecodedPixels decoded = DecodePixelsOwned(contentType, bytes, cancellationToken);
        return PdfImageXObject.RgbPng(decoded.Width, decoded.Height, decoded.Rgb, decoded.Alpha, cancellationToken);
    }

    public static PdfImageXObject CreateJpegPassthrough(byte[] bytes, JpegInfo info) =>
        PdfImageXObject.Jpeg(info.Width, info.Height, bytes, info.ComponentCount, info.BitsPerComponent, info.InvertedCmyk);

    public static DecodedPixels DecodePixelsOwned(string contentType, byte[] bytes, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (IsPngContentType(contentType))
        {
            return PngImage.ReadOwned(bytes, cancellationToken);
        }

        if (IsBmpContentType(contentType))
        {
            return BmpImage.ReadOwned(bytes, cancellationToken);
        }

        if (IsJpegContentType(contentType))
        {
            return JpegImage.ReadOwned(bytes, cancellationToken);
        }

        if (IsEmfContentType(contentType) && EmfRasterImage.TryReadDib(bytes, out var info, out var bits))
        {
            return BmpImage.ReadDibOwned(info, bits, cancellationToken, "EMF bitmap");
        }

        throw new NotSupportedException("Unsupported image content type.");
    }
}
