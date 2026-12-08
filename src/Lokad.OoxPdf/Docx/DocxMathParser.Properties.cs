using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal static partial class DocxMathParser
{
    private static DocxMathNode ReadFraction(XElement element, DocxMathRow numerator, DocxMathRow denominator,
        Func<XElement, string, DocxTextRun> readRun, DocxHyperlinkSpan? hyperlink, CancellationToken token)
    {
        bool valid = ReadPropertyOwner(element, "fPr", out XElement? owner, out XElement[] children);
        string? type = PropertyValue(owner, "type");
        // The horizontal rule has no glyph pair, and its control formatting
        // applies to neither operand.
        bool hasHorizontalRule = type is null or "bar";
        foreach (XElement property in children)
        {
            token.ThrowIfCancellationRequested();
            valid &= property.Name == MathNamespace + "ctrlPr" ? HasKnownControl(property, hasHorizontalRule) :
                property.Name == MathNamespace + "type" && HasKnownValueProperty(property);
        }
        XElement? control = owner?.Element(MathNamespace + "ctrlPr");
        DocxTextRun text = readRun(control ?? element, string.Empty);
        string? family = ControlFontFamily(control, text);
        if (valid && type == "lin" && numerator.Children.Count != 0 && denominator.Children.Count != 0)
        {
            var separator = new DocxMathRun(text with { Text = "/" }, null, null)
                { ExplicitFontFamily = family, Hyperlink = hyperlink };
            return new DocxMathRow([numerator, separator, denominator]);
        }
        return new DocxMathFraction(numerator, denominator, type)
        { HasUnsupportedProperties = !valid, ControlText = text, ControlFontFamily = family,
            ControlFontSize = control?.Element(WordprocessingNamespace + "rPr") is { } properties &&
                (properties.Element(WordprocessingNamespace + "sz") is not null ||
                 properties.Element(WordprocessingNamespace + "rStyle") is not null &&
                    text.StyleResolution.CharacterStyleFound) ? text.FontSize : null };
    }

    private static DocxMathScripts ReadScripts(XElement element, DocxMathRow basis, DocxMathRow? subscript, DocxMathRow? superscript,
        Func<XElement, string, DocxTextRun> readRun, CancellationToken token)
    {
        bool valid = ReadPropertyOwner(element, element.Name.LocalName + "Pr", out XElement? owner, out XElement[] children);
        bool paired = element.Name == MathNamespace + "sSubSup";
        foreach (XElement property in children)
        {
            token.ThrowIfCancellationRequested();
            // Explicitly disabled script alignment uses the same base-relative
            // placement as the omitted property.
            valid &= property.Name == MathNamespace + "ctrlPr" ? HasKnownControl(property) :
                paired && property.Name == MathNamespace + "alnScr" && HasKnownValueProperty(property) &&
                OoxBoolean.IsOff((string?)property.Attribute(MathNamespace + "val"));
        }
        XElement? control = owner?.Element(MathNamespace + "ctrlPr");
        DocxTextRun text = readRun(control ?? element, string.Empty);
        return new(basis, subscript, superscript)
        { Prescript = element.Name == MathNamespace + "sPre", HasUnsupportedProperties = !valid,
            ControlText = valid ? text : null, ControlFontFamily = ControlFontFamily(control, text) };
    }

    private static DocxMathFunction ReadFunction(XElement element, DocxMathRow name, DocxMathRow argument,
        Func<XElement, string, DocxTextRun> readRun, CancellationToken token)
    {
        bool valid = ReadPropertyOwner(element, "funcPr", out XElement? owner, out XElement[] children);
        foreach (var property in children)
        { token.ThrowIfCancellationRequested(); valid &= property.Name == MathNamespace + "ctrlPr" && HasKnownControl(property); }
        foreach (var role in ContentChildren(element))
        { token.ThrowIfCancellationRequested(); valid &= role.Attributes().All(a => a.IsNamespaceDeclaration) && HasOnlyWhitespaceText(role); }
        XElement? control = owner?.Element(MathNamespace + "ctrlPr");
        DocxTextRun text = readRun(control ?? element, string.Empty);
        return new(name, argument)
        { HasUnsupportedProperties = !valid, ControlText = text, ControlFontFamily = ControlFontFamily(control, text) };
    }

    private static bool HasKnownControl(XElement control) => HasKnownControl(control, allowKerning: false);

    private static DocxMathLimit ReadLimit(XElement element, DocxMathRow basis, DocxMathRow label,
        Func<XElement, string, DocxTextRun> readRun, CancellationToken token)
    {
        bool upper = element.Name == MathNamespace + "limUpp";
        bool valid = ReadPropertyOwner(element, upper ? "limUppPr" : "limLowPr", out XElement? owner, out XElement[] children);
        foreach (var property in children)
        { token.ThrowIfCancellationRequested(); valid &= property.Name == MathNamespace + "ctrlPr" && HasKnownControl(property); }
        foreach (var role in ContentChildren(element))
        { token.ThrowIfCancellationRequested(); valid &= role.Attributes().All(a => a.IsNamespaceDeclaration) && HasOnlyWhitespaceText(role); }
        var control = owner?.Element(MathNamespace + "ctrlPr");
        DocxTextRun? text = control is null ? null : readRun(control, string.Empty);
        return new(basis, label, upper)
        { HasUnsupportedProperties = !valid, ControlText = text, ControlFontFamily = text is null ? null : ControlFontFamily(control, text) };
    }

    private static bool HasKnownControl(XElement control, bool allowKerning) =>
        control.Attributes().All(a => a.IsNamespaceDeclaration) &&
        HasOnlyWhitespaceText(control) && control.Elements().Count() <= 1 &&
        control.Elements().All(p => p.Name == WordprocessingNamespace + "rPr" &&
            p.Attributes().All(a => a.IsNamespaceDeclaration) && HasOnlyWhitespaceText(p) &&
            !p.Elements(WordprocessingNamespace + "rPrChange").Skip(1).Any() &&
            !p.Elements(WordprocessingNamespace + "kern").Skip(1).Any() &&
            p.Elements().All(property => HasKnownControlProperty(property) ||
                IsValidControlKerning(property, allowActive: allowKerning)));

    private static bool IsValidControlKerning(XElement property, bool allowActive = true) =>
        property.Name == WordprocessingNamespace + "kern" && !property.HasElements &&
        HasOnlyWhitespaceText(property) &&
        property.Attributes().All(attribute => attribute.IsNamespaceDeclaration ||
            attribute.Name == WordprocessingNamespace + "val") &&
        property.Attribute(WordprocessingNamespace + "val") is { } value &&
        DocxKerningThreshold.TryGetMinimum(value.Value, out double minimum) &&
        (allowActive || minimum == 0d);

    private static bool HasPrintNeutralControl(XElement control) =>
        HasKnownControl(control, allowKerning: true) &&
        (control.Element(WordprocessingNamespace + "rPr") is not { } runProperties ||
            (runProperties.Element(WordprocessingNamespace + "caps") is null ||
             runProperties.Element(WordprocessingNamespace + "smallCaps") is null) &&
            runProperties.Elements().All(property => IsPrintNeutralControlProperty(property) ||
                IsValidControlKerning(property, allowActive: false)) &&
            !runProperties.Elements().GroupBy(property => property.Name).Any(group => group.Skip(1).Any()));

    private static bool HasTransparentBoxBehavior(XElement element, CancellationToken token)
    {
        if (!ReadPropertyOwner(element, "boxPr", out _, out XElement[] children)) return false;
        foreach (var property in children)
        {
            token.ThrowIfCancellationRequested();
            string? value = (string?)property.Attribute(MathNamespace + "val");
            bool neutral = property.Name == MathNamespace + "ctrlPr" ? HasPrintNeutralControl(property) :
                HasKnownValueProperty(property) && (property.Name.LocalName switch
                {
                    "opEmu" or "diff" => OoxBoolean.IsOff(value),
                    // These controls already measure as one box without internal breaks.
                    "noBreak" => OoxBoolean.IsOff(value) || HasBooleanValue(value) && ContainsSingleIndivisibleMathBox(element),
                    // Box alignment applies only with operator emulation, which still falls back.
                    "aln" => HasBooleanValue(value),
                    _ => false
                });
            if (!neutral) return false;
        }
        return true;
    }

    private static bool ContainsSingleIndivisibleMathBox(XElement box)
    {
        if (box.Element(MathNamespace + "e") is not { } argument) return false;
        using var items = ContentChildren(argument).GetEnumerator();
        if (!items.MoveNext()) return false;
        XElement child = items.Current;
        return !items.MoveNext() && (child.Name == MathNamespace + "rad" ||
            child.Name == MathNamespace + "f" && DocxMathFraction.IsIndivisibleType(PropertyValue(child.Element(MathNamespace + "fPr"), "type")));
    }

    private static bool IsVisibleTransparentPhantom(XElement element, CancellationToken token)
    {
        if (!ReadPropertyOwner(element, "phantPr", out XElement? owner, out XElement[] children) ||
            owner?.Element(MathNamespace + "transp") is null) return false;

        // The base can join the surrounding math row when its glyphs, dimensions
        // and operator spacing all participate in the ordinary layout.
        foreach (XElement property in children)
        {
            token.ThrowIfCancellationRequested();
            if (property.Name == MathNamespace + "ctrlPr")
            {
                if (!HasPrintNeutralControl(property)) return false;
                continue;
            }
            string? value = (string?)property.Attribute(MathNamespace + "val");
            if (!HasKnownValueProperty(property) || !HasBooleanValue(value)) return false;
            bool enabled = value is null || OoxBoolean.IsTrue(value);
            if (!(property.Name.LocalName switch
                {
                    "show" or "transp" => enabled,
                    "zeroWid" or "zeroAsc" or "zeroDesc" => !enabled,
                    _ => false
                })) return false;
        }
        return true;
    }

    private static bool IsHiddenFullMetricPhantom(XElement element, CancellationToken token)
    {
        if (!ReadPropertyOwner(element, "phantPr", out XElement? owner, out XElement[] children) ||
            owner?.Element(MathNamespace + "show") is null) return false;
        foreach (var property in children)
        {
            token.ThrowIfCancellationRequested();
            if (property.Name == MathNamespace + "ctrlPr" && HasPrintNeutralControl(property)) continue;
            if (!HasKnownValueProperty(property) || !OoxBoolean.IsOff((string?)property.Attribute(MathNamespace + "val")) ||
                property.Name.LocalName is not ("show" or "transp" or "zeroWid" or "zeroAsc" or "zeroDesc")) return false;
        }
        return true;
    }

    private static DocxMathBorderBox ReadBorderBox(XElement element, DocxMathRow basis,
        Func<XElement, string, DocxTextRun> readRun, CancellationToken token)
    {
        bool valid = ReadPropertyOwner(element, "borderBoxPr", out XElement? owner, out XElement[] children);
        foreach (var property in children)
        {
            token.ThrowIfCancellationRequested();
            valid &= property.Name == MathNamespace + "ctrlPr" && HasKnownControl(property);
        }
        var control = owner?.Element(MathNamespace + "ctrlPr");
        DocxTextRun? text = control is null ? null : readRun(control, string.Empty);
        return new(basis)
        { HasUnsupportedProperties = !valid, ControlText = text, ControlFontFamily = text is null ? null : ControlFontFamily(control, text) };
    }

    private static bool HasOnlyWhitespaceText(XElement element) =>
        string.IsNullOrWhiteSpace(string.Concat(element.Nodes().OfType<XText>().Select(t => t.Value)));

    private static DocxMathDecoration ReadDecoration(XElement element, DocxMathRow basis,
        Func<XElement, string, DocxTextRun> readRun, CancellationToken token)
    {
        bool accent = element.Name == MathNamespace + "acc";
        XName valueName = MathNamespace + (accent ? "chr" : "pos");
        bool valid = ReadPropertyOwner(element, accent ? "accPr" : "barPr", out XElement? owner, out XElement[] children);
        foreach (var property in children)
        {
            token.ThrowIfCancellationRequested();
            valid &= property.Name == MathNamespace + "ctrlPr" ? HasKnownControl(property) :
                property.Name == valueName && HasKnownValueProperty(property);
        }
        XElement argument = element.Element(MathNamespace + "e")!;
        valid &= argument.Attributes().All(a => a.IsNamespaceDeclaration) && HasOnlyWhitespaceText(argument);
        string? value = (string?)owner?.Element(valueName)?.Attribute(MathNamespace + "val");
        int? mark = accent && value is not null && Rune.TryGetRuneAt(value, 0, out var rune) &&
            rune.Utf16SequenceLength == value.Length ? rune.Value : null;
        var type = accent ? DocxMathDecorationKind.Accent : value == "bot" ? DocxMathDecorationKind.Underbar : DocxMathDecorationKind.Overbar;
        valid &= accent ? mark is not null : value is "top" or "bot";
        var control = owner?.Element(MathNamespace + "ctrlPr");
        DocxTextRun? text = control is null ? null : readRun(control, string.Empty);
        return new(basis, type, mark)
        { HasUnsupportedProperties = !valid, ControlText = text, ControlFontFamily = text is null ? null : ControlFontFamily(control, text) };
    }

    private static string? ControlFontFamily(XElement? control, DocxTextRun text) =>
        control?.Element(WordprocessingNamespace + "rPr") is { } properties &&
        (properties.Element(WordprocessingNamespace + "rFonts") is not null ||
         properties.Element(WordprocessingNamespace + "rStyle") is not null) ? text.FontFamily : null;

    private static DocxMathGroupCharacter ReadGroupCharacter(XElement element, DocxMathRow basis,
        Func<XElement, string, DocxTextRun> readRun, CancellationToken token)
    {
        bool valid = ReadPropertyOwner(element, "groupChrPr", out XElement? owner, out XElement[] children);
        foreach (var property in children)
        {
            token.ThrowIfCancellationRequested();
            valid &= property.Name == MathNamespace + "ctrlPr" ? HasKnownControl(property) :
                HasKnownValueProperty(property) && property.Name.LocalName is "chr" or "pos" or "vertJc";
        }
        XElement argument = element.Element(MathNamespace + "e")!;
        valid &= argument.Attributes().All(a => a.IsNamespaceDeclaration) && HasOnlyWhitespaceText(argument);
        string? value = ReadCharacter(owner, "chr");
        int? mark = value is not null && Rune.TryGetRuneAt(value, 0, out var rune) &&
            rune.Utf16SequenceLength == value.Length ? rune.Value : null;
        string? position = PropertyValue(owner, "pos"), alignment = PropertyValue(owner, "vertJc");
        bool above = position == "top";
        valid &= above ? alignment == "bot" && mark is 0x23DC or 0x23DE or 0x2192 :
            position == "bot" && alignment == "top" && mark is 0x23DD or 0x23DF or 0x2190;
        var control = owner?.Element(MathNamespace + "ctrlPr");
        DocxTextRun? text = control is null ? null : readRun(control, string.Empty);
        return new(basis, mark, above)
        { HasUnsupportedProperties = !valid, ControlText = text, ControlFontFamily = text is null ? null : ControlFontFamily(control, text) };
    }

    private static DocxMathDelimiter ReadDelimiter(XElement element, IReadOnlyList<DocxMathRow> arguments,
        Func<XElement, string, DocxTextRun> readRun, CancellationToken token)
    {
        bool valid = ReadPropertyOwner(element, "dPr", out XElement? owner, out XElement[] children);
        XElement? control = owner?.Element(MathNamespace + "ctrlPr");
        DocxTextRun text = readRun(control ?? element, string.Empty);
        foreach (XElement property in children)
        {
            token.ThrowIfCancellationRequested();
            if (property.Name == MathNamespace + "ctrlPr") { valid &= HasKnownControl(property); continue; }
            string? value = (string?)property.Attribute(MathNamespace + "val");
            valid &= HasKnownValueProperty(property) &&
                (property.Name.LocalName switch
                {
                    "begChr" or "endChr" or "sepChr" => HasCharacterValue(value),
                    "grow" => HasBooleanValue(value),
                    "shp" => value is null or "centered" or "match",
                    _ => false
                });
        }
        return new(arguments)
        {
            BeginCharacterValue = ReadCharacter(owner, "begChr"), EndCharacterValue = ReadCharacter(owner, "endChr"),
            SeparatorCharacterValue = ReadCharacter(owner, "sepChr"), GrowValue = ReadBoolean(owner, "grow"),
            ShapeValue = (string?)owner?.Element(MathNamespace + "shp")?.Attribute(MathNamespace + "val"),
            HasUnsupportedProperties = !valid, ControlText = text, ControlFontFamily = ControlFontFamily(control, text)
        };
    }

    private static DocxMathNary ReadNary(XElement element, DocxMathRow body, DocxMathRow lower, DocxMathRow upper,
        Func<XElement, string, DocxTextRun> readRun, CancellationToken token)
    {
        bool valid = ReadPropertyOwner(element, "naryPr", out XElement? owner, out XElement[] children);
        XElement? control = owner?.Element(MathNamespace + "ctrlPr");
        DocxTextRun text = readRun(control ?? element, string.Empty);
        foreach (XElement property in children)
        {
            token.ThrowIfCancellationRequested();
            if (property.Name == MathNamespace + "ctrlPr") { valid &= HasKnownControl(property); continue; }
            string? value = (string?)property.Attribute(MathNamespace + "val");
            valid &= HasKnownValueProperty(property) && (property.Name.LocalName switch
            {
                "chr" => HasCharacterValue(value),
                "grow" or "subHide" or "supHide" => HasBooleanValue(value),
                "limLoc" => value is null or "subSup" or "undOvr",
                _ => false
            });
        }
        return new(body, lower, upper)
        {
            CharacterValue = ReadCharacter(owner, "chr"), GrowValue = ReadBoolean(owner, "grow"),
            SubscriptHiddenValue = ReadBoolean(owner, "subHide"), SuperscriptHiddenValue = ReadBoolean(owner, "supHide"),
            LimitLocationValue = owner?.Element(MathNamespace + "limLoc") is { } location
                ? (string?)location.Attribute(MathNamespace + "val") ?? "undOvr" : null,
            HasUnsupportedProperties = !valid, ControlText = text, ControlFontFamily = ControlFontFamily(control, text)
        };
    }

    private static bool ReadPropertyOwner(XElement element, string name, out XElement? owner, out XElement[] children)
    {
        XElement[] properties = element.Elements().Where(IsProperty).ToArray();
        owner = element.Element(MathNamespace + name);children = owner?.Elements().ToArray() ?? [];
        return element.Attributes().All(a => a.IsNamespaceDeclaration) && HasOnlyWhitespaceText(element) &&
            properties.Length <= 1 && properties.All(p => p.Name == MathNamespace + name &&
                p.Attributes().All(a => a.IsNamespaceDeclaration) && HasOnlyWhitespaceText(p)) &&
            children.Select(p => p.Name).Distinct().Count() == children.Length;
    }

    internal static bool HasKnownValueProperty(XElement property) => property.Name.Namespace == MathNamespace &&
        !property.HasElements && string.IsNullOrWhiteSpace(property.Value) &&
        property.Attributes().All(a => a.IsNamespaceDeclaration || a.Name == MathNamespace + "val");
    private static bool HasCharacterValue(string? value) => value is null || value.Length <= 2 && value.EnumerateRunes().Count() <= 1;
    private static bool HasBooleanValue(string? value) => value is null || OoxBoolean.IsTrue(value) || OoxBoolean.IsOff(value);
    private static string? ReadCharacter(XElement? owner, string name) => owner?.Element(MathNamespace + name) is { } character
        ? (string?)character.Attribute(MathNamespace + "val") ?? string.Empty : null;
    private static bool? ReadBoolean(XElement? owner, string name) => owner?.Element(MathNamespace + name) is { } value
        ? OoxBoolean.ParseElement(value, false, valueAttributeName: MathNamespace + "val") : null;
}
