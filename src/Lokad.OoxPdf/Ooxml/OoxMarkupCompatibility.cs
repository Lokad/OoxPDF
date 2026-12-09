using System.Xml.Linq;

using Lokad.OoxPdf.Diagnostics;

namespace Lokad.OoxPdf.Ooxml;

// ISO 29500 Markup Compatibility subset (O02): exactly one AlternateContent
// representation survives load, so Descendants traversals can neither duplicate
// Choice and Fallback content nor silently keep both. The first Choice whose
// Requires prefixes all resolve to understood namespaces wins, else the Fallback,
// else the block is removed. Declared ProcessContent wrappers expose their children
// before format readers run. Declared ignorable attributes and the consumed
// compatibility rules do not participate in rendering eligibility.
// Other extension content keeps its existing fallback;
// this is a bounded subset, not a complete MCE/schema processor.
internal static class OoxMarkupCompatibility
{
    private static readonly HashSet<string> UnderstoodNamespaces = new(
        [
            "http://schemas.openxmlformats.org/drawingml/2006/main",
            "http://schemas.openxmlformats.org/presentationml/2006/main",
            "http://schemas.openxmlformats.org/drawingml/2006/chart",
            "http://schemas.openxmlformats.org/drawingml/2006/picture",

            "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
            "http://schemas.openxmlformats.org/officeDocument/2006/math",
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            "http://schemas.openxmlformats.org/package/2006/relationships",
            "http://schemas.openxmlformats.org/package/2006/content-types",

            // RV05 Word-authored floating textboxes (edge-floatbox.docx, Word COM): the
            // anchor hides in mc:Choice Requires="wps" with a VML Fallback. Keeping the
            // wps representation routes the box through floating layout instead of leaking
            // its text into body flow; other 2010-era namespaces stay on fallback.
            "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",

            "urn:schemas-microsoft-com:vml"
        ],
        StringComparer.Ordinal);

    // MustUnderstand scan (O02): true when an element demands a namespace outside
    // the understood set. Readers warn once per document; slides and DOCX story parts warn with their part names.
    public static bool HasUnrecognizedMustUnderstand(XDocument? document)
    {
        if (document?.Root is null)
        {
            return false;
        }

        // Normalization may remove the declaration's carrier or namespace scope.
        // Retain only the diagnostic fact, resolved while that scope still exists.
        return document.Annotation<MustUnderstandResult>()?.HasUnrecognized
            ?? document.Descendants().Any(HasUnrecognizedMustUnderstand);
    }

    private static bool HasUnrecognizedMustUnderstand(XElement element)
    {
        string? demand = (string?)element.Attribute(OoxNamespaces.MarkupCompatibilityNamespace + "MustUnderstand");
        return demand is not null && demand.Split([' ', '\t', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries)
            .Any(prefix => !UnderstoodNamespaces.Contains(element.GetNamespaceOfPrefix(prefix)?.NamespaceName ?? string.Empty));
    }

    private sealed record MustUnderstandResult(bool HasUnrecognized);

    // O02: one must-understand warning per part per document. Slides warn with
    // their slide index; shared master/layout parts warn once no matter how many
    // slides use them; DOCX story parts warn without one. Repeat loads of the
    // same part stay quiet through the gate.
    public static void WarnMustUnderstandOnce(
        XDocument? document,
        string? partName,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        HashSet<string>? warnedParts,
        int? slideIndex = null)
    {
        if (diagnosticSink is null || warnedParts is null || !HasUnrecognizedMustUnderstand(document))
        {
            return;
        }

        if (!warnedParts.Add(partName ?? ""))
        {
            return;
        }

        diagnosticSink(CreateMustUnderstandWarning(partName, slideIndex));
    }

    public static OoxPdfDiagnostic CreateMustUnderstandWarning(string? partName, int? slideIndex = null) =>
        new(
            "OOXML_MUST_UNDERSTAND",
            OoxPdfSeverity.Warning,
            "A must-understand declaration requires unsupported or unresolved namespaces; conversion continues with partial compatibility handling.",
            partName,
            SlideIndex: slideIndex,
            PageIndex: null,
            Feature: "must-understand",
            Fallback: "Partial compatibility");

    public static void Normalize(XDocument? document, CancellationToken cancellationToken = default)
    {
        if (document?.Root is null)
        {
            return;
        }

        bool unrecognized = document.Annotation<MustUnderstandResult>()?.HasUnrecognized ?? false;
        Dictionary<XElement, XElement?>? projectedParents = null;
        Func<XElement, XElement?> parentOf = GetProjectedParent;
        Visit(document.Root);
        document.RemoveAnnotations<MustUnderstandResult>();
        document.AddAnnotation(new MustUnderstandResult(unrecognized));

        void Visit(XElement element)
        {
            cancellationToken.ThrowIfCancellationRequested();
            XNamespace compatibility = OoxNamespaces.MarkupCompatibilityNamespace;
            if (element.Name == compatibility + "AlternateContent")
            {
                unrecognized |= HasUnrecognizedMustUnderstand(element);
                XElement? owner = GetProjectedParent(element);
                XElement? selected = element.Elements(compatibility + "Choice")
                    .FirstOrDefault(choice => IsUnderstoodChoice(choice, owner, parentOf));
                if (selected is null)
                {
                    selected = element.Element(compatibility + "Fallback");
                    if (selected is null) { element.Remove(); return; }
                    PreservePreferredChartGalleryStyle(element, selected, owner);
                }
                unrecognized |= HasUnrecognizedMustUnderstand(selected);
                VisitTransparentChildren(selected, element.Parent);
                Unwrap(element, selected);
                return;
            }

            bool ignored = IsIgnorableExtension(element, parentOf, out bool processContent, cancellationToken);
            // Descendant readers consume this tree directly. Leaving an ignored
            // subtree attached would expose its payload to those readers.
            if (ignored && !processContent) { element.Remove(); return; }
            unrecognized |= HasUnrecognizedMustUnderstand(element);
            if (ignored) VisitTransparentChildren(element, element.Parent);
            else VisitChildren(element);
            RemoveIgnoredAttributes(element, cancellationToken);
            if (element.Name == OoxNamespaces.WordprocessingNamespace + "drawing")
                KeepLastWordDrawingPlacement(element, cancellationToken);
            if (ignored && processContent) { Unwrap(element, element); }
        }

        void VisitTransparentChildren(XElement content, XElement? parent)
        {
            // Ownership checks see the eventual parent. Keep the original
            // ancestry attached while resolving namespace prefixes and MCE rules.
            projectedParents ??= new(ReferenceEqualityComparer.Instance);
            projectedParents.Add(content, parent);
            VisitChildren(content);
            projectedParents.Remove(content);
        }

        XElement? GetProjectedParent(XElement child)
        {
            XElement? parent = child.Parent;
            while (parent is not null && projectedParents?.TryGetValue(parent, out var projected) == true)
                parent = projected;
            return parent;
        }

        void VisitChildren(XElement parent)
        {
            // Child normalization can replace its container; retain the next sibling
            // without allocating a snapshot for every ordinary XML element.
            for (XNode? child = parent.FirstNode; child is not null;)
            {
                XNode? next = child.NextNode;
                if (child is XElement element) { Visit(element); }
                child = next;
            }
        }
    }

    // MS-OI29500 §17.3.3.9: Word uses the last inline or anchor in a drawing.
    // Select it after markup compatibility has resolved representational choices.
    private static void KeepLastWordDrawingPlacement(XElement drawing, CancellationToken cancellationToken)
    {
        XName inline = OoxNamespaces.WordprocessingDrawingNamespace + "inline";
        XName anchor = OoxNamespaces.WordprocessingDrawingNamespace + "anchor";
        bool selected = false;
        for (XNode? node = drawing.LastNode; node is not null;)
        {
            cancellationToken.ThrowIfCancellationRequested();
            XNode? previous = node.PreviousNode;
            if (node is XElement placement && (placement.Name == inline || placement.Name == anchor))
            {
                if (selected) placement.Remove();
                else selected = true;
            }
            node = previous;
        }
    }

    private static bool IsIgnorableExtension(XElement element, Func<XElement, XElement?> parentOf,
        out bool processContent, CancellationToken cancellationToken)
    {
        processContent = false;
        if (UnderstoodNamespaces.Contains(element.Name.NamespaceName) || OoxXml.IsOwnedDrawingSvgBlip(element, parentOf) ||
            OoxXml.IsOwnedDrawingHyperlinkColor(element, parentOf) ||
            element.Name == OoxNamespaces.Office2012WordNamespace + "footnoteColumns" &&
                parentOf(element)?.Name == OoxNamespaces.WordprocessingNamespace + "sectPr" ||
            element.Name.Namespace == OoxNamespaces.Chart2013Namespace && OoxXml.IsOwnedChartRangeLabelExtension(element, parentOf) ||
            // The direct gallery scalar is already supported independently of
            // the remaining c14 vocabulary and its AlternateContent fallback.
            !element.HasElements && ReadChartGalleryStyleValue(element) is not null &&
                parentOf(element)?.Name == OoxNamespaces.ChartNamespace + "chartSpace" ||
            element.Name.Namespace == OoxNamespaces.Office2010WordDrawingNamespace &&
                IsWordAnchorPercentageOffset(element, parentOf(element), parentOf)) { return false; }
        bool ignorable = false;
        XNamespace compatibility = OoxNamespaces.MarkupCompatibilityNamespace;
        // Resolve inherited declarations at their owner, before any wrapper is
        // removed. Rebinding a prefix below that owner must not retarget its rule.
        // The XML depth bound limits this walk; no per-element scope copies remain.
        foreach (XElement scope in element.AncestorsAndSelf())
        {
            cancellationToken.ThrowIfCancellationRequested();
            ignorable |= DeclaresIgnorableNamespace(scope, element.Name.Namespace);
            if (scope.Attribute(compatibility + "ProcessContent") is XAttribute content)
            {
                foreach (string name in content.Value.Split([' ', '\t', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries))
                {
                    int colon = name.IndexOf(':');
                    if (colon <= 0 || colon == name.Length - 1) { continue; }
                    processContent |= scope.GetNamespaceOfPrefix(name[..colon])?.NamespaceName == element.Name.NamespaceName &&
                        (name[(colon + 1)..] == element.Name.LocalName || name[(colon + 1)..] == "*");
                }
            }
            if (ignorable && processContent) { break; }
        }
        return ignorable;
    }

    private static bool DeclaresIgnorableNamespace(XElement scope, XNamespace xmlNamespace)
    {
        string? prefixes = (string?)scope.Attribute(OoxNamespaces.MarkupCompatibilityNamespace + "Ignorable");
        if (prefixes is null) return false;
        foreach (string prefix in prefixes.Split([' ', '\t', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries))
        {
            if (scope.GetNamespaceOfPrefix(prefix) == xmlNamespace) return true;
        }
        return false;
    }

    private static void RemoveIgnoredAttributes(XElement element, CancellationToken cancellationToken)
    {
        // Descendants have been processed. The owner's Ignorable declaration
        // still governs its other attributes regardless of source order.
        XAttribute? ignorable = null;
        for (XAttribute? attribute = element.FirstAttribute; attribute is not null;)
        {
            cancellationToken.ThrowIfCancellationRequested();
            XAttribute? next = attribute.NextAttribute;
            XName name = attribute.Name;
            if (name.Namespace == OoxNamespaces.MarkupCompatibilityNamespace)
            {
                if (name.LocalName == "Ignorable") ignorable = attribute;
                else if (name.LocalName is "ProcessContent" or "MustUnderstand" or "PreserveAttributes" or "PreserveElements")
                    attribute.Remove();
            }
            else if (!attribute.IsNamespaceDeclaration && IsIgnorableAttribute(element, name, cancellationToken))
            {
                attribute.Remove();
            }
            attribute = next;
        }
        ignorable?.Remove();
    }

    private static bool IsIgnorableAttribute(XElement element, XName name, CancellationToken cancellationToken)
    {
        XNamespace xmlNamespace = name.Namespace;
        if (xmlNamespace == XNamespace.None || xmlNamespace == XNamespace.Xml ||
            UnderstoodNamespaces.Contains(xmlNamespace.NamespaceName)) { return false; }

        // Comment thread identifiers are understood individually. Their
        // namespaces still use the existing AlternateContent fallback.
        if (name == OoxNamespaces.Office2010WordNamespace + "paraId" ||
            xmlNamespace == OoxNamespaces.Office2012WordNamespace && name.LocalName is "paraId" or "paraIdParent" or "done")
            return false;
        if (name == OoxNamespaces.Office2012WordNamespace + "restartNumberingAfterBreak" &&
            element.Name == OoxNamespaces.WordprocessingNamespace + "abstractNum")
            return false;

        foreach (XElement scope in element.AncestorsAndSelf())
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (DeclaresIgnorableNamespace(scope, xmlNamespace)) return true;
        }
        return false;
    }

    private static void Unwrap(XElement wrapper, XElement content)
    {
        XNode[] children = content.Nodes().ToArray();
        // Detach instead of cloning so existing semantic annotations, including
        // preferred chart-gallery styles, survive container removal.
        foreach (XNode child in children) { child.Remove(); }
        wrapper.ReplaceWith(children);
    }

    private static void PreservePreferredChartGalleryStyle(XElement alternate, XElement fallback, XElement? chartSpace)
    {
        if (chartSpace?.Name != OoxNamespaces.ChartNamespace + "chartSpace")
        {
            return;
        }

        XNamespace compatibility = OoxNamespaces.MarkupCompatibilityNamespace;
        // Preserve the preferred chart-gallery declaration without opting into
        // other unsupported c14 content or changing the selected fallback tree.
        XElement? preferred = alternate.Elements(compatibility + "Choice").FirstOrDefault();
        XElement? preferredStyle = preferred is not null && !preferred.Elements().Skip(1).Any() ? preferred.Elements().FirstOrDefault() : null;
        XElement? fallbackStyle = !fallback.Elements().Skip(1).Any() ? fallback.Elements().FirstOrDefault() : null;
        string[] required = ((string?)preferred?.Attribute("Requires") ?? string.Empty)
            .Split([' ', '\t', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries);
        if (required.Length == 1 &&
            preferred?.GetNamespaceOfPrefix(required[0]) == OoxNamespaces.ChartStyle2010Namespace &&
            fallbackStyle?.Name == OoxNamespaces.ChartNamespace + "style" &&
            ReadChartGalleryStyleValue(preferredStyle) is { } style)
        {
            chartSpace.AddAnnotation(new ChartGalleryChoice(style));
        }

    }

    private sealed record ChartGalleryChoice(int Value);

    internal static int? ReadPreferredChartGalleryStyle(XElement? chartSpace)
    {
        XElement? direct = chartSpace?.Element(OoxNamespaces.ChartStyle2010Namespace + "style");
        return ReadChartGalleryStyleValue(direct) ?? chartSpace?.Annotation<ChartGalleryChoice>()?.Value;
    }

    private static int? ReadChartGalleryStyleValue(XElement? element) =>
        element?.Name == OoxNamespaces.ChartStyle2010Namespace + "style" &&
        int.TryParse((string?)element.Attribute("val"), out int value) && value is >= 101 and <= 148
            ? value : null;

    private static bool IsWordAnchorPercentageOffset(XElement offset, XElement? position, Func<XElement, XElement?> parentOf)
    {
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        if (offset.HasElements || position is null || parentOf(position)?.Name != wp + "anchor") return false;
        return offset.Name == OoxNamespaces.Office2010WordDrawingNamespace + "pctPosHOffset" && position.Name == wp + "positionH" ||
            offset.Name == OoxNamespaces.Office2010WordDrawingNamespace + "pctPosVOffset" && position.Name == wp + "positionV";
    }

    private static bool IsWordAnchorPercentageChoice(XElement choice, XElement? owner, Func<XElement, XElement?> parentOf)
    {
        // The positioning scalar is understood. Other content in wp14 still
        // uses the ordinary markup-compatibility choice and fallback rules.
        using var elements = choice.Elements().GetEnumerator();
        if (!elements.MoveNext()) return false;
        XElement payload = elements.Current;
        if (elements.MoveNext()) return false;
        if (IsWordAnchorPercentageOffset(payload, owner, parentOf))
            return OoxXml.TryParsePercentage(payload.Value, out _);

        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace, a = OoxNamespaces.DrawingNamespace;
        XNamespace wps = OoxNamespaces.WordprocessingShapeNamespace;
        if (owner?.Name != wp + "anchor" || owner.Element(wp + "wrapNone") is null ||
            payload.Elements().Take(2).ToArray() is not [var offset] ||
            !IsWordAnchorPercentageOffset(offset, payload, _ => owner) ||
            !OoxXml.TryParsePercentage(offset.Value, out _))
            return false;

        // Word can wrap the whole axis in AlternateContent. Recognize this
        // form for its unwrapped rectangles while preserving other fallbacks.
        var shape = owner.Element(a + "graphic")?.Element(a + "graphicData")?.Element(wps + "wsp");
        var properties = shape?.Element(wps + "spPr");
        return shape is not null && shape.Element(wps + "txbx") is null &&
            (string?)properties?.Element(a + "prstGeom")?.Attribute("prst") == "rect" &&
            properties?.Element(a + "solidFill") is not null && properties.Element(a + "ln")?.Element(a + "noFill") is not null;
    }

    private static bool IsOwnedExtensionChoice(XElement choice, XElement? owner, Func<XElement, XElement?> parentOf,
        XNamespace requiredNamespace)
    {
        if (requiredNamespace != OoxNamespaces.DrawingSvgNamespace && requiredNamespace != OoxNamespaces.Chart2013Namespace)
            return false;

        // An extension choice must contain one supported element at its projected owner.
        using var elements = choice.Elements().GetEnumerator();
        if (!elements.MoveNext()) return false;
        XElement leaf = elements.Current;
        if (elements.MoveNext() || leaf.Name.Namespace != requiredNamespace) return false;

        XElement? ProjectedParent(XElement element) => ReferenceEquals(element, leaf) ? owner : parentOf(element);
        return requiredNamespace == OoxNamespaces.DrawingSvgNamespace
            ? !leaf.HasElements &&
                !string.IsNullOrWhiteSpace((string?)leaf.Attribute(OoxNamespaces.RelationshipsNamespace + "embed")) &&
                OoxXml.IsOwnedDrawingSvgBlip(leaf, ProjectedParent)
            : OoxXml.IsOwnedChartRangeLabelExtension(leaf, ProjectedParent);
    }

    private static bool IsUnderstoodChoice(XElement choice, XElement? owner, Func<XElement, XElement?> parentOf)
    {
        string requires = (string?)choice.Attribute("Requires") ?? string.Empty;
        string[] prefixes = requires.Split([' ', '\t', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries);
        if (prefixes.Length == 0)
        {
            return true;
        }

        foreach (string prefix in prefixes)
        {
            XNamespace? required = choice.GetNamespaceOfPrefix(prefix);
            if (!UnderstoodNamespaces.Contains(required?.NamespaceName ?? string.Empty) &&
                !(required == OoxNamespaces.Office2010WordDrawingNamespace && IsWordAnchorPercentageChoice(choice, owner, parentOf)) &&
                !(required is not null && IsOwnedExtensionChoice(choice, owner, parentOf, required)))
            {
                return false;
            }
        }

        return true;
    }
}
