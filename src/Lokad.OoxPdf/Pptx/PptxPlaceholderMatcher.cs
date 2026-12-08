using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Pptx;

internal static class PptxPlaceholderMatcher
{

    internal static IReadOnlyList<XElement> FindInheritedPlaceholderShapes(XElement shape, IReadOnlyList<XDocument> placeholderSources)
    {
        XElement? placeholder = ReadShapePlaceholder(shape);
        if (placeholder is null)
        {
            return [];
        }

        var matches = new List<XElement>();
        foreach (XDocument source in placeholderSources)
        {
            if (PptxSceneBuilder.GetShapeTree(source) is { } tree &&
                FindMatchingPlaceholderShape(tree, placeholder, requireIndex: false) is { } match)
                matches.Add(match);
        }

        return matches;
    }

    internal static string? ReadTextStylePlaceholderType(XElement shape, IReadOnlyList<XElement> owners)
    {
        XElement? placeholder = ReadShapePlaceholder(shape);
        string? direct = (string?)placeholder?.Attribute("type");
        if (direct is not null || !TryReadIndex((string?)placeholder?.Attribute("idx"), out uint index))
            return direct;

        // An indexed placeholder can omit its type on the slide and layout.
        // Keep the frame matcher's fallback separate from text style ownership.
        for (int i = owners.Count - 1; i >= 0; i--)
        {
            XElement? owner = ReadShapePlaceholder(owners[i]);
            if ((string?)owner?.Attribute("type") is { } type &&
                TryReadIndex((string?)owner.Attribute("idx"), out uint ownerIndex) && index == ownerIndex)
                return type;
        }
        return null;
    }

    internal static XElement? FindPictureLayoutPlaceholder(XElement picture, IReadOnlyList<XDocument> placeholderSources)
    {
        XElement? placeholder = ReadPlaceholder(picture.Element(PresentationNamespace + "nvPicPr"));
        if (placeholder is null)
        {
            return null;
        }

        foreach (XDocument source in placeholderSources)
        {
            if (source.Root?.Name == PresentationNamespace + "sldLayout" && PptxSceneBuilder.GetShapeTree(source) is { } tree)
                return FindMatchingPlaceholderShape(tree, placeholder, requireIndex: true);
        }

        return null;
    }

    private static XElement? FindMatchingPlaceholderShape(XElement tree, XElement placeholder, bool requireIndex)
    {
        string? type = (string?)placeholder.Attribute("type");
        // Picture frame lookup uses the schema default when a placeholder omits idx.
        string? defaultIndex = requireIndex ? "0" : null;
        string? index = (string?)placeholder.Attribute("idx") ?? defaultIndex;
        bool hasNumericIndex = TryReadIndex(index, out uint numericIndex);
        // A picture without its own frame needs a layout owner with a valid index.
        // Keep the text placeholder matcher's existing type and malformed-index recovery.
        if (requireIndex && (!hasNumericIndex || numericIndex == uint.MaxValue))
        {
            return null;
        }

        XElement? indexMatch = null;
        XElement? typeMatch = null;
        string normalizedType = NormalizePlaceholderType(type);
        foreach (XElement candidate in EnumerateShapes(tree))
        {
            XElement? candidatePlaceholder = ReadShapePlaceholder(candidate);
            if (candidatePlaceholder is null)
            {
                continue;
            }

            string? candidateType = (string?)candidatePlaceholder.Attribute("type");
            string? candidateIndex = (string?)candidatePlaceholder.Attribute("idx") ?? defaultIndex;
            bool sameIndex = index is not null && (candidateIndex == index ||
                hasNumericIndex && TryReadIndex(candidateIndex, out uint candidateNumericIndex) &&
                candidateNumericIndex == numericIndex);
            if (sameIndex && type is not null && candidateType == type)
            {
                return candidate;
            }

            if (sameIndex)
            {
                indexMatch ??= candidate;
            }

            if (!requireIndex && NormalizePlaceholderType(candidateType) == normalizedType)
            {
                typeMatch ??= candidate;
            }
        }

        return indexMatch ?? typeMatch;
    }

    private static bool TryReadIndex(string? value, out uint index) =>
        uint.TryParse(value.AsSpan().Trim(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out index);

    internal static XElement? ReadShapePlaceholder(XElement shape) =>
        ReadPlaceholder(shape.Element(PresentationNamespace + "nvSpPr"));

    private static XElement? ReadPlaceholder(XElement? nonVisualProperties) =>
        nonVisualProperties?.Element(PresentationNamespace + "nvPr")?.Element(PresentationNamespace + "ph");

    // Template placeholders can provide defaults even when their own paint is
    // suppressed. Walk drawing groups without entering unrelated markup.
    private static IEnumerable<XElement> EnumerateShapes(XElement owner)
    {
        foreach (XElement element in owner.Elements())
        {
            if (element.Name == PresentationNamespace + "sp")
                yield return element;
            else if (element.Name == PresentationNamespace + "grpSp")
            {
                foreach (XElement shape in EnumerateShapes(element))
                    yield return shape;
            }
        }
    }

    private static string NormalizePlaceholderType(string? type)
    {
        return string.IsNullOrEmpty(type) ? "body" : type;
    }
}
