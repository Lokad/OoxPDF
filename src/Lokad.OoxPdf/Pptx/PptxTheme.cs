using System.Diagnostics.CodeAnalysis;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Pptx;

internal sealed class PptxTheme
{
    private PptxTheme(
        IReadOnlyDictionary<string, RgbColor> colors,
        string? majorLatinFont,
        string? majorEastAsianFont,
        string? majorComplexScriptFont,
        string? minorLatinFont,
        string? minorEastAsianFont,
        string? minorComplexScriptFont,
        IReadOnlyList<XElement> fillStyles,
        IReadOnlyList<XElement> backgroundFillStyles,
        IReadOnlyList<XElement> lineStyles,
        IReadOnlyList<XElement> effectStyles,
        string? shapeTextAnchor = null)
    {
        Colors = colors;
        MajorLatinFont = majorLatinFont;
        MajorEastAsianFont = majorEastAsianFont;
        MajorComplexScriptFont = majorComplexScriptFont;
        MinorLatinFont = minorLatinFont;
        MinorEastAsianFont = minorEastAsianFont;
        MinorComplexScriptFont = minorComplexScriptFont;
        this.fillStyles = fillStyles;
        this.backgroundFillStyles = backgroundFillStyles;
        LineStyles = lineStyles;
        EffectStyles = effectStyles;
        ShapeTextAnchor = shapeTextAnchor;
    }

    public IReadOnlyDictionary<string, RgbColor> Colors { get; }

    public string? MajorLatinFont { get; }

    public string? MajorEastAsianFont { get; }

    public string? MajorComplexScriptFont { get; }

    public string? MinorLatinFont { get; }

    public string? MinorEastAsianFont { get; }

    public string? MinorComplexScriptFont { get; }

    private readonly IReadOnlyList<XElement> fillStyles;
    private readonly IReadOnlyList<XElement> backgroundFillStyles;

    public IReadOnlyList<XElement> LineStyles { get; }

    public IReadOnlyList<XElement> EffectStyles { get; }

    public string? ShapeTextAnchor { get; }

    public static PptxTheme Empty { get; } = new(new Dictionary<string, RgbColor>(), null, null, null, null, null, null, [], [], [], []);

    public static PptxTheme Parse(XDocument document, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        XElement? schemes = ReadSchemeOwner(document);
        var colors = ReadColors(schemes?.Element(DrawingNamespace + "clrScheme"), cancellationToken);

        XElement? fontScheme = schemes?.Element(DrawingNamespace + "fontScheme");
        string? majorLatin = (string?)fontScheme?
            .Element(DrawingNamespace + "majorFont")?
            .Element(DrawingNamespace + "latin")?
            .Attribute("typeface");
        string? majorEastAsian = (string?)fontScheme?
            .Element(DrawingNamespace + "majorFont")?
            .Element(DrawingNamespace + "ea")?
            .Attribute("typeface");
        string? majorComplexScript = (string?)fontScheme?
            .Element(DrawingNamespace + "majorFont")?
            .Element(DrawingNamespace + "cs")?
            .Attribute("typeface");
        string? minorLatin = (string?)fontScheme?
            .Element(DrawingNamespace + "minorFont")?
            .Element(DrawingNamespace + "latin")?
            .Attribute("typeface");
        string? minorEastAsian = (string?)fontScheme?
            .Element(DrawingNamespace + "minorFont")?
            .Element(DrawingNamespace + "ea")?
            .Attribute("typeface");
        string? minorComplexScript = (string?)fontScheme?
            .Element(DrawingNamespace + "minorFont")?
            .Element(DrawingNamespace + "cs")?
            .Attribute("typeface");

        XElement? formatScheme = schemes?.Element(DrawingNamespace + "fmtScheme");
        IReadOnlyList<XElement> fillStyles = formatScheme?
            .Element(DrawingNamespace + "fillStyleLst")?
            .Elements()
            .Select(element => new XElement(element))
            .ToArray() ?? [];
        IReadOnlyList<XElement> backgroundFillStyles = formatScheme?
            .Element(DrawingNamespace + "bgFillStyleLst")?
            .Elements()
            .Select(element => new XElement(element))
            .ToArray() ?? [];
        IReadOnlyList<XElement> lineStyles = formatScheme?
            .Element(DrawingNamespace + "lnStyleLst")?
            .Elements(DrawingNamespace + "ln")
            .Select(element => new XElement(element))
            .ToArray() ?? [];
        IReadOnlyList<XElement> effectStyles = formatScheme?
            .Element(DrawingNamespace + "effectStyleLst")?
            .Elements(DrawingNamespace + "effectStyle")
            .Select(element => new XElement(element))
            .ToArray() ?? [];

        string? shapeTextAnchor = (string?)document.Root?.Element(DrawingNamespace + "objectDefaults")?
            .Element(DrawingNamespace + "spDef")?.Element(DrawingNamespace + "bodyPr")?.Attribute("anchor");
        return new PptxTheme(colors, majorLatin, majorEastAsian, majorComplexScript, minorLatin, minorEastAsian, minorComplexScript,
            fillStyles, backgroundFillStyles, lineStyles, effectStyles, shapeTextAnchor);
    }

    private static XElement? ReadSchemeOwner(XDocument document)
    {
        // Extension payloads may contain additional schemes. Resolve only the
        // schemes defined by the theme or override itself.
        XElement? root = document.Root;
        if (root?.Name == DrawingNamespace + "themeOverride") return root;
        return root?.Name == DrawingNamespace + "theme" ? root.Element(DrawingNamespace + "themeElements") : null;
    }

    internal static IReadOnlyDictionary<string, RgbColor> ReadColors(XDocument document, CancellationToken cancellationToken) =>
        ReadColors(ReadSchemeOwner(document)?.Element(DrawingNamespace + "clrScheme"), cancellationToken);

    private static IReadOnlyDictionary<string, RgbColor> ReadColors(XElement? colorScheme, CancellationToken cancellationToken)
    {
        var colors = new Dictionary<string, RgbColor>(StringComparer.Ordinal);
        foreach (XElement colorElement in colorScheme?.Elements() ?? [])
        {
            cancellationToken.ThrowIfCancellationRequested();
            // Read base colors and transforms through the same parser as direct
            // paint. An empty theme leaves recursive scheme references unresolved.
            if (PptxColorResolver.TryReadSolidColor(colorElement, Empty, PptxColorMap.Default, out RgbColor color))
                colors[colorElement.Name.LocalName] = color;
        }
        return colors;
    }

    public bool TryResolveColor(string schemeColor, PptxColorMap colorMap, out RgbColor color)
    {
        string mappedColor = colorMap.ResolveSchemeColor(schemeColor);
        return Colors.TryGetValue(mappedColor, out color) ||
            (!string.Equals(mappedColor, schemeColor, StringComparison.Ordinal) && Colors.TryGetValue(schemeColor, out color));
    }

    public PptxThemeTypefaceResolution ResolveTypefaceWithSource(string? typeface)
    {
        return typeface switch
        {
            "+mj-lt" => new(typeface, MajorLatinFont, PptxThemeTypefaceSource.MajorLatin),
            "+mj-ea" when MajorEastAsianFont is not null => new(typeface, MajorEastAsianFont, PptxThemeTypefaceSource.MajorEastAsian),
            "+mj-ea" => new(typeface, MajorLatinFont, PptxThemeTypefaceSource.MajorEastAsianFallbackLatin),
            "+mj-cs" when MajorComplexScriptFont is not null => new(typeface, MajorComplexScriptFont, PptxThemeTypefaceSource.MajorComplexScript),
            "+mj-cs" => new(typeface, MajorLatinFont, PptxThemeTypefaceSource.MajorComplexScriptFallbackLatin),
            "+mn-lt" => new(typeface, MinorLatinFont, PptxThemeTypefaceSource.MinorLatin),
            "+mn-ea" when MinorEastAsianFont is not null => new(typeface, MinorEastAsianFont, PptxThemeTypefaceSource.MinorEastAsian),
            "+mn-ea" => new(typeface, MinorLatinFont, PptxThemeTypefaceSource.MinorEastAsianFallbackLatin),
            "+mn-cs" when MinorComplexScriptFont is not null => new(typeface, MinorComplexScriptFont, PptxThemeTypefaceSource.MinorComplexScript),
            "+mn-cs" => new(typeface, MinorLatinFont, PptxThemeTypefaceSource.MinorComplexScriptFallbackLatin),
            null or "" => new(typeface, MinorLatinFont, PptxThemeTypefaceSource.DefaultMinorLatin),
            _ => new(typeface, typeface, PptxThemeTypefaceSource.Direct)
        };
    }

    public XElement? GetFillStyle(int index)
    {
        if (index < 1000)
            return index > 0 && index <= fillStyles.Count ? fillStyles[index - 1] : null;

        int slot = index - 1001;
        return slot >= 0 && slot < backgroundFillStyles.Count ? backgroundFillStyles[slot] : null;
    }

    public bool TryGetLineStyle(int index, [NotNullWhen(true)] out XElement? lineStyle)
    {
        if (index > 0 && index <= LineStyles.Count)
        {
            lineStyle = LineStyles[index - 1];
            return true;
        }

        lineStyle = null;
        return false;
    }

    public bool TryGetEffectStyle(int index, [NotNullWhen(true)] out XElement? effectStyle)
    {
        if (index > 0 && index <= EffectStyles.Count)
        {
            effectStyle = EffectStyles[index - 1];
            return true;
        }

        effectStyle = null;
        return false;
    }

}

internal sealed class PptxColorMap
{
    private static readonly string[] SchemeSlots =
    [
        "bg1",
        "tx1",
        "bg2",
        "tx2",
        "accent1",
        "accent2",
        "accent3",
        "accent4",
        "accent5",
        "accent6",
        "hlink",
        "folHlink"
    ];

    private PptxColorMap(IReadOnlyDictionary<string, string> mappings)
    {
        Mappings = mappings;
    }

    public IReadOnlyDictionary<string, string> Mappings { get; }

    public static PptxColorMap Default { get; } = new(new Dictionary<string, string>(StringComparer.Ordinal)
    {
        ["bg1"] = "lt1",
        ["tx1"] = "dk1",
        ["bg2"] = "lt2",
        ["tx2"] = "dk2",
        ["accent1"] = "accent1",
        ["accent2"] = "accent2",
        ["accent3"] = "accent3",
        ["accent4"] = "accent4",
        ["accent5"] = "accent5",
        ["accent6"] = "accent6",
        ["hlink"] = "hlink",
        ["folHlink"] = "folHlink"
    });

    public string ResolveSchemeColor(string schemeColor)
    {
        return Mappings.TryGetValue(schemeColor, out string? mappedColor) && !string.IsNullOrWhiteSpace(mappedColor)
            ? mappedColor
            : schemeColor;
    }

    public static PptxColorMap FromElement(XElement? colorMapElement)
    {
        return FromElement(colorMapElement, Default);
    }

    public static PptxColorMap FromElement(XElement? colorMapElement, PptxColorMap inheritedMap)
    {
        if (colorMapElement is null)
        {
            return inheritedMap;
        }

        var mappings = new Dictionary<string, string>(inheritedMap.Mappings, StringComparer.Ordinal);
        foreach (string slot in SchemeSlots)
        {
            string? mappedColor = OoxXml.TrimXmlToken((string?)colorMapElement.Attribute(slot));
            if (!string.IsNullOrWhiteSpace(mappedColor))
            {
                mappings[slot] = mappedColor;
            }
        }

        return mappings.Count == 0
            ? inheritedMap
            : new PptxColorMap(mappings);
    }
}

internal readonly record struct PptxThemeTypefaceResolution(
    string? RequestedTypeface,
    string? Typeface,
    PptxThemeTypefaceSource Source);

internal enum PptxThemeTypefaceSource
{
    Direct,
    DefaultMinorLatin,
    MajorLatin,
    MajorEastAsian,
    MajorEastAsianFallbackLatin,
    MajorComplexScript,
    MajorComplexScriptFallbackLatin,
    MinorLatin,
    MinorEastAsian,
    MinorEastAsianFallbackLatin,
    MinorComplexScript,
    MinorComplexScriptFallbackLatin,
    FollowText
}
