using System.Globalization;
using System.Text;
using System.Xml.Linq;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Ooxml;

// Numeric Parse readers reject malformed values. Numeric Read readers supply
// the caller's default. Boolean readers delegate to the shared OOXML vocabulary.
internal static class OoxXml
{
    // Extension payloads may contain additional schemes. Resolve only the
    // schemes defined by the theme or override itself.
    public static XElement? ReadDrawingThemeElements(XDocument? document)
    {
        XElement? root = document?.Root;
        if (root?.Name == DrawingNamespace + "themeOverride") return root;
        return root?.Name == DrawingNamespace + "theme" ? root.Element(DrawingNamespace + "themeElements") : null;
    }

    public static (string? Latin, string? EastAsian, string? ComplexScript) ReadDrawingThemeTypefaces(XElement? collection) =>
        ((string?)collection?.Element(DrawingNamespace + "latin")?.Attribute("typeface"),
         (string?)collection?.Element(DrawingNamespace + "ea")?.Attribute("typeface"),
         (string?)collection?.Element(DrawingNamespace + "cs")?.Attribute("typeface"));

    public static string? ReadDrawingShapePreset(XElement? shapeProperties) =>
        TrimXmlToken((string?)shapeProperties?.Element(DrawingNamespace + "prstGeom")?.Attribute("prst"));

    internal static string? TrimXmlToken(string? value)
    {
        if (value is null) return null;

        // The enumerated tokens read here have no internal whitespace.
        ReadOnlySpan<char> token = value.AsSpan().Trim(" \t\r\n".AsSpan());
        return token.Length == value.Length ? value : token.ToString();
    }

    // Decode ST_Xstring once so an escaped leading underscore preserves
    // the literal spelling of an escape.
    internal static string DecodeXString(string value)
    {
        StringBuilder? decoded = null;
        int copiedThrough = 0;
        int start = value.IndexOf("_x", StringComparison.Ordinal);
        while (start >= 0 && value.Length - start >= 7)
        {
            int searchFrom = start + 2;
            if (value[start + 6] == '_' &&
                ushort.TryParse(value.AsSpan(start + 2, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out ushort code))
            {
                decoded ??= new StringBuilder(value.Length);
                decoded.Append(value, copiedThrough, start - copiedThrough).Append((char)code);
                copiedThrough = searchFrom = start + 7;
            }
            start = value.IndexOf("_x", searchFrom, StringComparison.Ordinal);
        }
        return decoded is null ? value : decoded.Append(value, copiedThrough, value.Length - copiedThrough).ToString();
    }

    // Numeric identities compare by their integer value. Opaque identifiers
    // have separate comparison rules, and malformed decimal spellings stay intact.
    public static string? NormalizeDecimalId(string? value)
    {
        if (value is null) return null;
        ReadOnlySpan<char> number = value.AsSpan().Trim();
        int first = !number.IsEmpty && number[0] is '+' or '-' ? 1 : 0;
        if (first == number.Length) return value;
        for (int index = first; index < number.Length; index++)
        {
            if (number[index] is < '0' or > '9') return value;
        }
        bool negative = number[0] == '-';
        while (first < number.Length - 1 && number[first] == '0') first++;
        ReadOnlySpan<char> digits = number[first..];
        if (digits.Length == 1 && digits[0] == '0') return "0";
        if (number.Length == value.Length && first == (negative ? 1 : 0)) return value;
        return negative ? "-" + digits.ToString() : digits.ToString();
    }

    private static readonly XName DrawingSvgBlipName = DrawingSvgNamespace + "svgBlip";
    private const string DrawingSvgBlipExtensionUri = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";

    // The compatibility normalizer admits only the SVG leaf already consumed
    // by the selected-blip reader below.
    public static bool IsOwnedDrawingSvgBlip(XElement element, Func<XElement, XElement?> parentOf) =>
        element.Name == DrawingSvgBlipName &&
        parentOf(element) is { } extension && extension.Name == DrawingNamespace + "ext" &&
        parentOf(extension) is { } extensions && extensions.Name == DrawingNamespace + "extLst" &&
        parentOf(extensions)?.Name == DrawingNamespace + "blip";

    public static string? ReadDrawingSvgRelationshipId(XElement? blip, CancellationToken cancellationToken)
    {
        // Prefer the registered extension. Keep the first legacy entry for
        // drawings whose producers did not write the registered URI.
        XElement? legacy = null;
        foreach (XElement extension in blip?.Element(DrawingNamespace + "extLst")?.Elements(DrawingNamespace + "ext") ?? [])
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (extension.Element(DrawingSvgBlipName) is not { } svgBlip)
                continue;
            if (string.Equals((string?)extension.Attribute("uri"), DrawingSvgBlipExtensionUri, StringComparison.OrdinalIgnoreCase))
                return (string?)svgBlip.Attribute(RelationshipsNamespace + "embed");
            legacy ??= svgBlip;
        }

        return (string?)legacy?.Attribute(RelationshipsNamespace + "embed");
    }

    private static readonly XName DrawingHyperlinkColor = DrawingHyperlinkColorNamespace + "hlinkClr";
    private const string DrawingHyperlinkColorExtensionUri = "{A12FA001-AC4F-418D-AE19-62706E023703}";

    public static bool IsOwnedDrawingHyperlinkColor(XElement element, Func<XElement, XElement?> parentOf)
    {
        if (element.Name != DrawingHyperlinkColor ||
            parentOf(element) is not { } extension || extension.Name != DrawingNamespace + "ext" ||
            !string.Equals((string?)extension.Attribute("uri"), DrawingHyperlinkColorExtensionUri, StringComparison.OrdinalIgnoreCase) ||
            parentOf(extension) is not { } extensions || extensions.Name != DrawingNamespace + "extLst" ||
            parentOf(extensions) is not { } click || click.Name != DrawingNamespace + "hlinkClick" ||
            parentOf(click) is not { } properties || parentOf(properties) is not { } owner)
            return false;

        bool runOwner = properties.Name == DrawingNamespace + "rPr" &&
            (owner.Name == DrawingNamespace + "r" || owner.Name == DrawingNamespace + "fld");
        bool paragraphOwner = properties.Name == DrawingNamespace + "defRPr" && owner.Name == DrawingNamespace + "pPr";
        bool paragraphTextOwner = (runOwner || paragraphOwner) &&
            parentOf(owner) is { } paragraph && paragraph.Name == DrawingNamespace + "p" &&
            parentOf(paragraph) is { } body &&
            (body.Name == PresentationNamespace + "txBody" && parentOf(body)?.Name == PresentationNamespace + "sp" ||
             body.Name == DrawingNamespace + "txBody" && parentOf(body)?.Name == DrawingNamespace + "tc");
        return paragraphTextOwner || IsSlideOwnedTextBodyListRunProperties(properties, parentOf);
    }

    internal static bool IsSlideOwnedTextBodyListRunProperties(XElement properties, Func<XElement, XElement?> parentOf)
    {
        if (properties.Name != DrawingNamespace + "defRPr" ||
            parentOf(properties) is not { } level || level.Name.Namespace != DrawingNamespace ||
            level.Name.LocalName is not ("defPPr" or "lvl1pPr" or "lvl2pPr" or "lvl3pPr" or "lvl4pPr" or
                "lvl5pPr" or "lvl6pPr" or "lvl7pPr" or "lvl8pPr" or "lvl9pPr") ||
            parentOf(level) is not { } list || list.Name != DrawingNamespace + "lstStyle" ||
            parentOf(list) is not { } body || parentOf(body) is not { } bodyOwner)
            return false;

        XElement owner;
        if (body.Name == PresentationNamespace + "txBody" && bodyOwner.Name == PresentationNamespace + "sp")
        {
            owner = bodyOwner;
        }
        else if (body.Name == DrawingNamespace + "txBody" && bodyOwner.Name == DrawingNamespace + "tc" &&
            parentOf(bodyOwner) is { } row && row.Name == DrawingNamespace + "tr" &&
            parentOf(row) is { } table && table.Name == DrawingNamespace + "tbl" &&
            parentOf(table) is { } graphicData && graphicData.Name == DrawingNamespace + "graphicData" &&
            (string?)graphicData.Attribute("uri") == "http://schemas.openxmlformats.org/drawingml/2006/table" &&
            parentOf(graphicData) is { } graphic && graphic.Name == DrawingNamespace + "graphic" &&
            parentOf(graphic) is { } frame && frame.Name == PresentationNamespace + "graphicFrame")
        {
            owner = frame;
        }
        else
        {
            return false;
        }

        XElement? container = parentOf(owner);
        while (container?.Name == PresentationNamespace + "grpSp")
            container = parentOf(container);

        return container is not null && container.Name == PresentationNamespace + "spTree" &&
            parentOf(container) is { } commonSlide && commonSlide.Name == PresentationNamespace + "cSld" &&
            parentOf(commonSlide) is { } slide && slide.Name == PresentationNamespace + "sld" &&
            ReferenceEquals(slide, body.Document?.Root);
    }

    public static bool UsesDrawingHyperlinkTextColor(XElement? properties)
    {
        XElement? selector = properties?.Element(DrawingNamespace + "hlinkClick")?.Element(DrawingNamespace + "extLst")
            ?.Elements(DrawingNamespace + "ext").Elements(DrawingHyperlinkColor)
            .FirstOrDefault(element => IsOwnedDrawingHyperlinkColor(element, static child => child.Parent));
        return (string?)selector?.Attribute("val") == "tx";
    }

    private static readonly XName ChartRangeLabelFlag = Chart2013Namespace + "showDataLabelsRange";
    private static readonly XName ChartRangeLabels = Chart2013Namespace + "datalabelsRange";
    private static readonly XName ChartRangeLabelCache = Chart2013Namespace + "dlblRangeCache";
    private const string ChartRangeLabelFlagUri = "{CE6537A1-D6FC-4F65-9D91-7224C49458BB}";
    private const string ChartRangeLabelsUri = "{02D57815-91ED-43CB-92C2-25804820EDAC}";

    public static XElement? ReadChartRangeLabelFlag(XElement owner) =>
        ReadChartRangeLabelExtension(owner, ChartRangeLabelFlag);

    public static XElement? ReadChartRangeLabelCache(XElement owner) =>
        ReadChartRangeLabelExtension(owner, ChartRangeLabels)?.Element(ChartRangeLabelCache);

    private static XElement? ReadChartRangeLabelExtension(XElement owner, XName name) =>
        owner.Element(ChartNamespace + "extLst")?.Elements(ChartNamespace + "ext")
            .Elements(name).FirstOrDefault(element => IsOwnedChartRangeLabelExtension(element, static child => child.Parent));

    // Both the compatibility normalizer and the chart reader use these
    // exact owners. Other members of the extension namespace remain ignorable.
    public static bool IsOwnedChartRangeLabelExtension(XElement element, Func<XElement, XElement?> parentOf)
    {
        if (element.Name == ChartRangeLabelCache)
        {
            if (parentOf(element) is not { } range || range.Name != ChartRangeLabels) return false;
            element = range;
        }

        if (parentOf(element) is not { } extension || extension.Name != ChartNamespace + "ext" ||
            parentOf(extension) is not { } extensions || extensions.Name != ChartNamespace + "extLst")
            return false;

        XName? owner = parentOf(extensions)?.Name;
        string? uri = (string?)extension.Attribute("uri");
        return element.Name == ChartRangeLabels && owner == ChartNamespace + "ser" &&
                string.Equals(uri, ChartRangeLabelsUri, StringComparison.OrdinalIgnoreCase) ||
            element.Name == ChartRangeLabelFlag && (owner == ChartNamespace + "dLbls" || owner == ChartNamespace + "dLbl") &&
                string.Equals(uri, ChartRangeLabelFlagUri, StringComparison.OrdinalIgnoreCase);
    }

    public static double ReadDrawingPictureOpacity(XElement? blip, out string? amount)
    {
        XName modifierName = DrawingNamespace + "alphaModFix";
        XElement? first = blip?.Element(modifierName);
        // Keep the first authored token for inspection. Each fixed modifier
        // scales the alpha left by the preceding modifiers.
        amount = (string?)first?.Attribute("amt");
        double opacity = ReadScale(amount);
        foreach (XElement modifier in first?.ElementsAfterSelf(modifierName) ?? [])
            opacity *= ReadScale((string?)modifier.Attribute("amt"));
        return opacity;

        static double ReadScale(string? value) =>
            TryParsePercentage(value, out double scale) ? Math.Clamp(scale, 0d, 1d) : 1d;
    }

    // DrawingML accepts thousandths of a percent or a decimal percent literal.
    // Keep the existing Int32 policy for strict/try readers; color channels and
    // transforms below retain their existing Int64 fallback policy separately.
    public static bool TryParsePercentage(string? value, out double ratio)
    {
        ReadOnlySpan<char> text = value.AsSpan().Trim();
        if (!text.IsEmpty && text[^1] == '%')
        {
            if (decimal.TryParse(text[..^1], NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                CultureInfo.InvariantCulture, out decimal percent) &&
                percent >= int.MinValue / 1000m && percent <= int.MaxValue / 1000m)
            {
                // Decimal source units give both spellings the same rounded ratio.
                ratio = (double)(percent / 100m);
                return true;
            }
        }
        else if (int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int thousandths))
        {
            ratio = thousandths / 100000d;
            return true;
        }
        ratio = 0d;
        return false;
    }

    public static double ParsePercentage(string value) =>
        TryParsePercentage(value, out double ratio) ? ratio
            // Retain the strict readers' established format/overflow failures.
            : int.Parse(value, CultureInfo.InvariantCulture) / 100000d;

    public static double ReadOptionalPercentage(XElement? element, string name, double defaultValue)
    {
        string? value = (string?)element?.Attribute(name);
        return value.AsSpan().TrimEnd().EndsWith("%")
            ? TryParsePercentage(value, out double ratio) ? ratio : defaultValue
            : long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long thousandths)
                ? thousandths / 100000d : defaultValue;
    }

    public static long ParseRequiredLong(XElement element, XName name, string feature, bool allowPhysicalCoordinate = false)
    {
        string? value = (string?)element.Attribute(name);
        if (value is null)
        {
            throw new InvalidDataException("Missing required " + feature + " attribute [" + name.LocalName + "].");
        }

        try
        {
            return ParseLongValue(value, allowPhysicalCoordinate);
        }
        catch (Exception ex) when (ex is FormatException or OverflowException)
        {
            throw new InvalidDataException("Malformed " + feature + " attribute [" + name.LocalName + "].", ex);
        }
    }

    public static long ParseOptionalLong(XElement element, string name, long defaultValue, bool allowPhysicalCoordinate = false)
    {
        if (element.Attribute(name) is not { } attribute)
        {
            return defaultValue;
        }

        try
        {
            return ParseLongValue(attribute.Value, allowPhysicalCoordinate);
        }
        catch (Exception ex) when (ex is FormatException or OverflowException)
        {
            throw new InvalidDataException("Malformed attribute [" + name + "].", ex);
        }
    }

    private static long ParseLongValue(string value, bool allowPhysicalCoordinate) =>
        (allowPhysicalCoordinate ? OoxUnits.ReadCoordinateEmus(value) : null)
        ?? long.Parse(value, CultureInfo.InvariantCulture);

    public static long ReadOptionalLong(XElement? element, string name, long defaultValue)
    {
        return element?.Attribute(name) is { } attribute &&
            long.TryParse(attribute.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long value)
            ? value
            : defaultValue;
    }

    public static int ReadOptionalInt(XElement? element, string name, int defaultValue)
    {
        return element?.Attribute(name) is { } attribute &&
            int.TryParse(attribute.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int value)
            ? value
            : defaultValue;
    }

    public static double ReadOptionalDouble(XElement? element, string name, double defaultValue)
    {
        return element?.Attribute(name) is { } attribute &&
            double.TryParse(attribute.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)
            ? value
            : defaultValue;
    }

    public static bool ParseOptionalBool(XElement? element, string name)
    {
        return OoxBoolean.ParseAttribute(element, name, defaultValue: false);
    }

    public static bool ReadBool(XElement element, string name)
    {
        return OoxBoolean.IsXmlTrue((string?)element.Attribute(name));
    }
}
