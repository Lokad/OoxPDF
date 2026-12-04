using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Pptx;

internal static class PptxFormatSchemeResolver
{

    public static PptxFormatSchemeReference ResolveFillReference(XElement shape, PptxTheme theme)
    {
        XElement? reference = shape
            .Element(PresentationNamespace + "style")
            ?.Element(DrawingNamespace + "fillRef");
        int index = ReadIndex(reference, defaultValue: -1);
        // Both reserved indices select no fill, including when a color is supplied.
        if (index is 0 or 1000)
            return default;

        return index > 0 && theme.TryGetFillStyle(index, out XElement? style)
            ? new PptxFormatSchemeReference(reference, index, style)
            : new PptxFormatSchemeReference(reference, index, null);
    }

    public static PptxFormatSchemeReference ResolveLineReference(XElement shape, PptxTheme theme)
    {
        XElement? reference = shape
            .Element(PresentationNamespace + "style")
            ?.Element(DrawingNamespace + "lnRef");
        int index = ReadIndex(reference);
        return index > 0 && theme.TryGetLineStyle(index, out XElement? style)
            ? new PptxFormatSchemeReference(reference, index, style)
            : new PptxFormatSchemeReference(reference, index, null);
    }

    public static int ReadIndex(XElement? reference, int defaultValue = 0)
    {
        return reference?.Attribute("idx") is { } attribute &&
            int.TryParse(attribute.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int index)
            ? index
            : defaultValue;
    }
}

internal readonly record struct PptxFormatSchemeReference(
    XElement? Reference,
    int Index,
    XElement? Style);
