using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Pptx;

// Shared run-attribute interpretation for scene building and rendering. Raw source
// stays provenance: callers keep the original elements for everything else.
internal static class PptxRunTextAttributeReaders
{
    internal static PptxSceneTableCellTextStyle BelowParagraphDefaults(
        PptxSceneTableCellTextStyle tableStyle, XElement? paragraphDefaults)
    {
        // Only authored paragraph defaults outrank the table style. Merged
        // theme/master defaults remain below it; an explicit false clears bold.
        return tableStyle with
        {
            Color = HasRunTextFill(paragraphDefaults) ? null : tableStyle.Color,
            Bold = paragraphDefaults?.Attribute("b") is null && tableStyle.Bold
        };
    }

    internal static double ReadFontSize(XElement? runProperties, XElement? defaultRunProperties)
    {
        return (runProperties?.Attribute("sz") ?? defaultRunProperties?.Attribute("sz")) is { } size
            ? int.Parse(size.Value, CultureInfo.InvariantCulture) / 100d
            : 18d;
    }

    internal static double ReadCharacterSpacing(XElement? runProperties, XElement? defaultRunProperties)
    {
        return ReadOptionalCharacterSpacing(runProperties) ?? ReadOptionalCharacterSpacing(defaultRunProperties) ?? 0d;
    }

    internal static double? ReadOptionalCharacterSpacing(XElement? runProperties)
    {
        return int.TryParse((string?)runProperties?.Attribute("spc"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int spacing)
            ? spacing / 100d
            : null;
    }

    internal static double ReadBaselineOffset(XElement? runProperties, XElement? defaultRunProperties, double fontSize)
    {
        return (runProperties?.Attribute("baseline") ?? defaultRunProperties?.Attribute("baseline")) is { } baseline
            ? fontSize * OoxXml.ParsePercentage(baseline.Value)
            : 0d;
    }

    internal static bool IsStrikeEnabled(string? value)
    {
        return value is not null && !value.Equals("noStrike", StringComparison.OrdinalIgnoreCase);
    }

    internal static string? ReadUnderlineValue(XElement? runProperties, XElement? defaultRunProperties)
    {
        return (string?)(runProperties?.Attribute("u") ?? defaultRunProperties?.Attribute("u"));
    }

    internal static string? ReadStrikeValue(XElement? runProperties, XElement? defaultRunProperties)
    {
        return (string?)(runProperties?.Attribute("strike") ?? defaultRunProperties?.Attribute("strike"));
    }

    internal static bool HasTextNoFill(XElement? runProperties) =>
        runProperties?.Element(OoxNamespaces.DrawingNamespace + "noFill") is not null;

    internal static bool HasRunTextFill(XElement? runProperties)
    {
        if (runProperties is null)
        {
            return false;
        }

        XNamespace ns = runProperties.Name.Namespace;
        return runProperties.Element(ns + "solidFill") is not null ||
            runProperties.Element(ns + "noFill") is not null ||
            runProperties.Element(ns + "gradFill") is not null;
    }
    internal static string? ReadTextCapsValue(XElement? runProperties, XElement? defaultRunProperties)
    {
        return OoxXml.TrimXmlToken((string?)(runProperties?.Attribute("cap") ?? defaultRunProperties?.Attribute("cap")));
    }

}
