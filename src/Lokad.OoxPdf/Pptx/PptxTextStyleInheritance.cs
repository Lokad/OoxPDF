using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Pptx;

internal enum PptxParagraphStyleLayerKind
{
    ShapeListStyle,
    InheritedPlaceholderListStyle,
    MasterPlaceholderListStyle,
    LayoutPlaceholderListStyle,
    InheritedTextStyle,
    DefaultTextStyle,
    ParagraphProperties
}

internal sealed record PptxParagraphStyleLayer(string Name, PptxParagraphStyleLayerKind Kind, XElement? Source);

internal static class PptxTextStyleInheritance
{
    public static int ReadParagraphLevel(XElement? paragraphProperties) =>
        OoxXml.ReadOptionalInt(paragraphProperties, "lvl", 0);

    public static string ParagraphLevelName(int level) =>
        "lvl" + (Math.Clamp(level, 0, 8) + 1).ToString(CultureInfo.InvariantCulture) + "pPr";

    public static IReadOnlyList<PptxParagraphStyleLayer> ReadParagraphLayers(XElement shape, XElement textBody,
        IReadOnlyList<XElement> placeholders, IReadOnlyList<XDocument> placeholderSources, XElement? defaultTextStyle,
        string levelName)
    {
        var layers = new List<PptxParagraphStyleLayer>
        {
            new("shape.lstStyle", PptxParagraphStyleLayerKind.ShapeListStyle,
                FindParagraphStyle(textBody.Element(DrawingNamespace + "lstStyle"), levelName))
        };
        for (int index = placeholders.Count - 1; index >= 0; index--)
        {
            XElement placeholder = placeholders[index];
            var kind = ReadPlaceholderLayerKind(placeholder, index, placeholderSources.Count);
            string name = kind switch
            {
                PptxParagraphStyleLayerKind.MasterPlaceholderListStyle => "master.placeholder.lstStyle",
                PptxParagraphStyleLayerKind.LayoutPlaceholderListStyle => "layout.placeholder.lstStyle",
                _ => $"inherited.placeholder[{index}].lstStyle"
            };
            XElement? styles = placeholder.Element(PresentationNamespace + "txBody")?.Element(DrawingNamespace + "lstStyle");
            layers.Add(new(name, kind, FindParagraphStyle(styles, levelName)));
        }

        XElement? inheritedStyle = FindInheritedTextStyle(
            PptxPlaceholderMatcher.ReadTextStylePlaceholderType(shape, placeholders), placeholderSources, levelName);
        // An ordinary slide textbox takes its tab grid from its own style or
        // presentation defaults. Other inherited paragraph properties still apply.
        if (inheritedStyle?.Attribute("defTabSz") is not null &&
            shape.Document?.Root?.Name == PresentationNamespace + "sld" &&
            PptxPlaceholderMatcher.ReadShapePlaceholder(shape) is null &&
            OoxXml.ParseOptionalBool(shape.Element(PresentationNamespace + "nvSpPr")?
                .Element(PresentationNamespace + "cNvSpPr"), "txBox"))
        {
            inheritedStyle = new XElement(inheritedStyle);
            inheritedStyle.Attribute("defTabSz")!.Remove();
        }
        layers.Add(new("inherited.txStyle", PptxParagraphStyleLayerKind.InheritedTextStyle, inheritedStyle));
        layers.Add(new("defaultTextStyle", PptxParagraphStyleLayerKind.DefaultTextStyle,
            FindParagraphStyle(defaultTextStyle, levelName)));
        return layers;
    }

    private static XElement? FindInheritedTextStyle(string? placeholderType, IReadOnlyList<XDocument> placeholderSources, string levelName)
    {
        string styleName = placeholderType switch
        {
            "title" or "ctrTitle" => "titleStyle",
            "body" or "subTitle" => "bodyStyle",
            _ => "otherStyle"
        };
        foreach (XDocument source in placeholderSources)
        {
            XElement? style = source.Root?
                .Element(PresentationNamespace + "txStyles")
                ?.Element(PresentationNamespace + styleName);
            XElement? level = FindParagraphStyle(style, levelName);
            if (level is not null)
            {
                return level;
            }
        }

        return null;
    }

    private static PptxParagraphStyleLayerKind ReadPlaceholderLayerKind(XElement placeholder, int sourceIndex, int sourceCount)
    {
        return (placeholder.Document?.Root?.Name.LocalName, sourceCount, sourceIndex) switch
        {
            ("sldMaster", _, _) => PptxParagraphStyleLayerKind.MasterPlaceholderListStyle,
            ("sldLayout", _, _) => PptxParagraphStyleLayerKind.LayoutPlaceholderListStyle,
            (_, 2, 0) => PptxParagraphStyleLayerKind.MasterPlaceholderListStyle,
            (_, 2, _) => PptxParagraphStyleLayerKind.LayoutPlaceholderListStyle,
            _ => PptxParagraphStyleLayerKind.InheritedPlaceholderListStyle
        };
    }

    private static XElement? FindParagraphStyle(XElement? styles, string levelName)
    {
        return styles?.Element(DrawingNamespace + levelName) ??
            styles?.Element(DrawingNamespace + "defPPr");
    }
}
