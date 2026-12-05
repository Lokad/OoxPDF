using System.Buffers.Binary;

namespace Lokad.OoxPdf.Imaging;

internal static class BmpImage
{
    public static DecodedPixels ReadOwned(byte[] bytes, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (bytes.Length < 54 || bytes[0] != (byte)'B' || bytes[1] != (byte)'M')
        {
            throw new InvalidDataException("Data is not a BMP image.");
        }

        int pixelOffset = I32(bytes, 10);
        int dibSize = I32(bytes, 14);
        if (dibSize < 40 || dibSize > bytes.Length - 14 ||
            pixelOffset < 14 + dibSize || pixelOffset >= bytes.Length)
        {
            throw new InvalidDataException("BMP header is invalid.");
        }

        return ReadDibOwned(bytes.AsSpan(14, dibSize), bytes.AsSpan(pixelOffset), cancellationToken);
    }

    internal static DecodedPixels ReadDibOwned(ReadOnlySpan<byte> info, ReadOnlySpan<byte> bits,
        CancellationToken cancellationToken, string format = "BMP")
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (info.Length < 40)
        {
            throw new InvalidDataException($"{format} header is invalid.");
        }

        int width = I32(info, 4);
        int signedHeight = I32(info, 8);
        ushort planes = BinaryPrimitives.ReadUInt16LittleEndian(info[12..]);
        ushort bitsPerPixel = BinaryPrimitives.ReadUInt16LittleEndian(info[14..]);
        int compression = I32(info, 16);
        if (width <= 0 || signedHeight == 0 || planes != 1 || compression != 0 || bitsPerPixel is not (24 or 32))
        {
            throw new NotSupportedException($"Unsupported {format} format: width={width}, height={signedHeight}, bitsPerPixel={bitsPerPixel}, compression={compression}.");
        }

        if (signedHeight == int.MinValue)
        {
            throw new InvalidDataException($"{format} header is invalid.");
        }

        int height = Math.Abs(signedHeight);
        ImagePixelBudget.Check(width, height, format);
        bool topDown = signedHeight < 0;
        int bytesPerPixel = bitsPerPixel / 8;
        long stride = ((long)width * bytesPerPixel + 3L) / 4L * 4L;
        if (stride * height > bits.Length)
        {
            throw new InvalidDataException($"{format} pixel data is truncated.");
        }

        int stride32 = checked((int)stride);

        IMemoryReservation? storage = OoxMemory.Reserve(OoxConversionBudget.Current?.Memory, (long)width * height * 3);
        try
        {
            cancellationToken.ThrowIfCancellationRequested();
            var rgb = new byte[width * height * 3];
            for (int y = 0; y < height; y++)
            {
                if ((y & 255) == 0)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                }
                int sourceY = topDown ? y : height - 1 - y;
                int source = sourceY * stride32;
                int target = y * width * 3;
                for (int x = 0; x < width; x++)
                {
                    rgb[target++] = bits[source + 2];
                    rgb[target++] = bits[source + 1];
                    rgb[target++] = bits[source];
                    source += bytesPerPixel;
                }
            }
            cancellationToken.ThrowIfCancellationRequested();
            var result = new DecodedPixels(width, height, rgb, alpha: null, storage);
            storage = null;
            return result;
        }
        finally { storage?.Dispose(); }
    }

    private static int I32(ReadOnlySpan<byte> bytes, int offset) =>
        BinaryPrimitives.ReadInt32LittleEndian(bytes[offset..]);
}
