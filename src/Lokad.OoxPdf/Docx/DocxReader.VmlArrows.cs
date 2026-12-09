using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pptx;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    private static bool TryReadInlineVmlArrow(XElement shape, out DocxInlineArrow arrow,
        out double width, out double height, CancellationToken token)
    {
        arrow = default;
        width = height = 0d;
        XNamespace v = VmlNamespace, w = WordprocessingNamespace;
        if (shape.Name != v + "shape" || shape.HasElements || shape.Parent is not { } pict ||
            pict.Name != w + "pict" || pict.Parent is not { } run || run.Name != w + "r" ||
            DocxSourceXml.FindStoredSourceOwner(run, token) is not { } paragraph || paragraph.Name != w + "p" ||
            DocxSourceXml.FindStoredSourceOwner(paragraph, token, inlineContent: false)?.Name != w + "body" ||
            pict.Elements().Take(3).ToArray() is not [var type, var onlyShape] || onlyShape != shape ||
            (string?)shape.Attribute("type") is not { Length: > 1 } reference || !reference.StartsWith('#') ||
            (string?)type.Attribute("id") != reference[1..] || !IsCanonicalVmlArrowType(type) ||
            shape.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace != XNamespace.None ||
                 attribute.Name.LocalName is not ("id" or "type" or "style" or "fillcolor" or "filled" or
                     "strokecolor" or "stroked" or "strokeweight"))) ||
            !TryReadInlineArrowSize(shape, out width, out height) ||
            !TryReadInlineArrowColor(shape, "filled", "fillcolor", new(255, 255, 255), out var fill) ||
            !TryReadInlineArrowColor(shape, "stroked", "strokecolor", default, out var stroke) ||
            fill is null && stroke is null)
            return false;

        // The VML default outline is a single 96-DPI pixel.
        double strokeWidth = .75d;
        if (stroke is not null && shape.Attribute("strokeweight") is { } weight &&
            !TryReadInlineArrowLength(weight.Value, out strokeWidth)) return false;
        arrow = new(fill, stroke, strokeWidth);
        return true;
    }

    private static bool IsCanonicalVmlArrowType(XElement type)
    {
        XNamespace v = VmlNamespace, office = OfficeVmlNamespace;
        // spt identifies the preset family. Only use its default geometry when
        // the coordinate bounds, adjustments and outline agree with it.
        return type.Name == v + "shapetype" && (string?)type.Attribute(office + "spt") == "13" &&
            (string?)type.Attribute("coordsize") == "21600,21600" && (string?)type.Attribute("adj") == "16200,5400" &&
            (string?)type.Attribute("path") == "m@0,l@0@1,0@1,0@2@0@2@0,21600,21600,10800xe" &&
            type.Attributes().All(attribute => attribute.IsNamespaceDeclaration || attribute.Name == office + "spt" ||
                attribute.Name.Namespace == XNamespace.None && attribute.Name.LocalName is "id" or "coordsize" or "adj" or "path") &&
            type.Elements().Take(5).ToArray() is [var stroke, var formulas, var path, var handles] &&
            stroke.Name == v + "stroke" && !stroke.HasElements && (string?)stroke.Attribute("joinstyle") == "miter" &&
            stroke.Attributes().All(attribute => attribute.IsNamespaceDeclaration || attribute.Name == "joinstyle") &&
            formulas.Name == v + "formulas" && formulas.Attributes().All(attribute => attribute.IsNamespaceDeclaration) &&
            formulas.Elements().All(formula => formula.Name == v + "f" && !formula.HasElements &&
                formula.Attributes().All(attribute => attribute.IsNamespaceDeclaration || attribute.Name == "eqn")) &&
            formulas.Elements().Select(formula => (string?)formula.Attribute("eqn")).SequenceEqual(
                ["val #0", "val #1", "sum height 0 #1", "sum 10800 0 #1", "sum width 0 #0", "prod @4 @3 10800", "sum width 0 @5"]) &&
            path.Name == v + "path" && !path.HasElements && path.Attributes().All(attribute => attribute.IsNamespaceDeclaration ||
                attribute.Name == "textboxrect" || attribute.Name.Namespace == office &&
                    attribute.Name.LocalName is "connecttype" or "connectlocs" or "connectangles") &&
            handles.Name == v + "handles" && handles.Attributes().All(attribute => attribute.IsNamespaceDeclaration) &&
            handles.Elements().Take(2).ToArray() is [var handle] && handle.Name == v + "h" && !handle.HasElements;
    }

    private static bool TryReadInlineArrowSize(XElement shape, out double width, out double height)
    {
        width = height = 0d;
        if ((string?)shape.Attribute("style") is not { } style) return false;
        ReadOnlySpan<char> declarations = style;
        foreach (Range range in declarations.Split(';'))
        {
            var declaration = declarations[range].Trim();
            if (declaration.IsEmpty) continue;
            int separator = declaration.IndexOf(':');
            if (separator <= 0 || !TryReadInlineArrowLength(declaration[(separator + 1)..], out double length))
                return false;
            var name = declaration[..separator].Trim();
            if (width == 0d && name.Equals("width", StringComparison.OrdinalIgnoreCase)) width = length;
            else if (height == 0d && name.Equals("height", StringComparison.OrdinalIgnoreCase)) height = length;
            else return false;
        }
        return width > 0d && height > 0d;
    }

    private static bool TryReadInlineArrowLength(ReadOnlySpan<char> value, out double points)
    {
        points = 0d;
        value = value.Trim();
        return !value.IsEmpty && char.IsAsciiLetter(value[^1]) && TryParseVmlLengthPoints(value.ToString(), out points);
    }

    private static bool TryReadInlineArrowColor(XElement shape, string enabledName, string colorName,
        RgbColor defaultColor, out RgbColor? color)
    {
        color = null;
        string? enabled = OoxXml.TrimXmlToken((string?)shape.Attribute(enabledName));
        if (enabled is "f" or "false" or "0") return true;
        if (enabled is not (null or "t" or "true" or "1")) return false;
        string? value = OoxXml.TrimXmlToken((string?)shape.Attribute(colorName));
        if (value is null) color = defaultColor;
        else if (value is ['#', ..] && RgbColor.TryParse(value[1..], out var rgb)) color = rgb;
        else return false;
        return true;
    }

    private static bool IsSupportedVmlArrowElement(XElement element, CancellationToken token)
    {
        XNamespace v = VmlNamespace;
        if (element.Name == v + "shape") return TryReadInlineVmlArrow(element, out _, out _, out _, token);
        // The formulas and edit handles are inert only in a recognized local
        // definition. An unrelated customized VML payload still warns.
        return element.Name.LocalName is "formulas" or "f" or "handles" or "h" &&
            element.Ancestors(v + "shapetype").FirstOrDefault() is { } type &&
            type.ElementsAfterSelf().FirstOrDefault() is { } shape && TryReadInlineVmlArrow(shape, out _, out _, out _, token);
    }
}
