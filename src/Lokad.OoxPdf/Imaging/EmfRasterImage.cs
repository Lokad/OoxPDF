using System.Buffers.Binary;

namespace Lokad.OoxPdf.Imaging;

internal static class EmfRasterImage
{
    private const int EmfHeaderSize = 88;
    private const int StretchDibitsSize = 80;
    private const int BitmapInfoSize = 40;
    private const int EndOfFileSize = 20;
    private const int Header = 1;
    private const int EndOfFile = 14;
    private const int StretchDibits = 81;
    private const int Signature = 0x464D4520;
    private const int SourceCopy = 0x00CC0020;

    // MS-EMF single-bitmap envelope. Borrow only a complete opaque DIB and
    // leave the size and transform of the image to its OOXML owner.
    public static bool TryReadDib(ReadOnlySpan<byte> data, out ReadOnlySpan<byte> info, out ReadOnlySpan<byte> bits)
    {
        info = default;
        bits = default;
        int eofOffset = data.Length - EndOfFileSize;
        if (eofOffset < EmfHeaderSize + StretchDibitsSize + BitmapInfoSize ||
            ReadInt32(data, 0) != Header || ReadInt32(data, 40) != Signature || ReadInt32(data, 44) != 0x00010000 ||
            ReadInt32(data, 48) != data.Length || ReadInt32(data, 52) != 3 ||
            ReadInt32(data, 24) != 0 || ReadInt32(data, 28) != 0 ||
            ReadInt32(data, 32) <= 0 || ReadInt32(data, 36) <= 0 || ReadInt32(data, 68) != 0)
            return false;

        int bitmapOffset = ReadInt32(data, 4);
        if (bitmapOffset < EmfHeaderSize || bitmapOffset > eofOffset - StretchDibitsSize - BitmapInfoSize ||
            (bitmapOffset & 3) != 0)
            return false;

        ReadOnlySpan<byte> record = data[bitmapOffset..eofOffset];
        ReadOnlySpan<byte> eof = data[eofOffset..];
        if (ReadInt32(eof, 0) != EndOfFile || ReadInt32(eof, 4) != EndOfFileSize ||
            ReadInt32(eof, 8) != 0 || ReadInt32(eof, 16) != EndOfFileSize ||
            ReadInt32(record, 0) != StretchDibits || ReadInt32(record, 4) != record.Length ||
            !record.Slice(8, 16).SequenceEqual(data.Slice(8, 16)) ||
            ReadInt32(record, 8) != 0 || ReadInt32(record, 12) != 0 ||
            ReadInt32(record, 24) != 0 || ReadInt32(record, 28) != 0 ||
            ReadInt32(record, 32) != 0 || ReadInt32(record, 36) != 0 ||
            ReadInt32(record, 64) != 0 || ReadInt32(record, 68) != SourceCopy)
            return false;

        int infoOffset = ReadInt32(record, 48);
        int bitsOffset = ReadInt32(record, 56);
        int bitsSize = ReadInt32(record, 60);
        if (ReadInt32(record, 52) != BitmapInfoSize ||
            infoOffset < StretchDibitsSize || infoOffset > record.Length - BitmapInfoSize ||
            bitsOffset < infoOffset + BitmapInfoSize || bitsOffset > record.Length ||
            bitsSize != record.Length - bitsOffset || (infoOffset & 3) != 0 || (bitsOffset & 3) != 0)
            return false;

        ReadOnlySpan<byte> header = record.Slice(infoOffset, BitmapInfoSize);
        int width = ReadInt32(header, 4);
        int height = ReadInt32(header, 8);
        int destinationWidth = ReadInt32(record, 72);
        long pixels = (long)width * height;
        if (ReadInt32(header, 0) != BitmapInfoSize ||
            BinaryPrimitives.ReadUInt16LittleEndian(header[12..]) != 1 ||
            BinaryPrimitives.ReadUInt16LittleEndian(header[14..]) != 32 ||
            ReadInt32(header, 16) != 0 || ReadInt32(header, 32) != 0 ||
            width <= 0 || height <= 0 ||
            width > ImagePixelBudget.MaxDimension || height > ImagePixelBudget.MaxDimension ||
            pixels > ImagePixelBudget.MaxPixels || bitsSize != pixels * 4 ||
            (ReadInt32(header, 20) != 0 && ReadInt32(header, 20) != bitsSize) ||
            ReadInt32(record, 40) != destinationWidth ||
            ReadInt32(record, 44) != height || ReadInt32(record, 76) != height ||
            ReadInt32(record, 16) != destinationWidth - 1L || ReadInt32(record, 20) != height - 1 ||
            (destinationWidth != width && destinationWidth != width + 1))
            return false;

        // Word's raster-only export can extend an otherwise identical source
        // and destination by one column. The DIB supplies exactly its saved pixels.
        info = header;
        bits = record.Slice(bitsOffset, bitsSize);
        return true;
    }

    private static int ReadInt32(ReadOnlySpan<byte> data, int offset) =>
        BinaryPrimitives.ReadInt32LittleEndian(data[offset..]);
}
