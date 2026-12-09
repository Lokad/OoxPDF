using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    // A lock or an unclosed field keeps the result literal. The opcode remains
    // available for source inspection.
    private static string? ResolveFieldPlaceholder(string? instruction, bool preserveStoredResult = false,
        bool requireOpcodeTerminator = false)
        => preserveStoredResult ? null : DocxFieldText.Placeholder(ResolveFieldKind(instruction, requireOpcodeTerminator));

    private static string? ResolveSimpleFieldPlaceholder(XElement field, DocxFieldKind kind) =>
        OoxBoolean.IsTrue((string?)field.Attribute(WordprocessingNamespace + "fldLock"))
            ? null : DocxFieldText.Placeholder(kind);

    private static bool HasSimpleFieldPlaceholder(XElement element) =>
        element.Name == WordprocessingNamespace + "fldSimple" &&
        ResolveSimpleFieldPlaceholder(element, ResolveFieldKind((string?)element.Attribute(WordprocessingNamespace + "instr"))) is not null;

    private sealed record ComputedSimpleFieldFragment(XElement Source, bool OwnsCounter);

    private sealed record ComplexFieldFlow(OoxPdfDocxMarkupMode Mode,
        IReadOnlyDictionary<XElement, ComplexFieldProjection> Projections, bool HasUnsupported);
    private sealed record DocxComplexFieldScanState(XElement Begin, StringBuilder Instruction,
        bool UsesOriginalInstruction, bool HasSeparate, bool HasCachedResult);
    private sealed record ComplexFieldProjection(bool Unclosed, DocxCounterFormat? Format = null,
        bool SuppressInstructionOperandPaint = false);

    private static bool HasUnsupportedComplexFields(XDocument document, OoxPdfDocxMarkupMode markupMode, CancellationToken token)
    {
        var inspected = new HashSet<XElement>();
        foreach (XElement marker in document.Descendants())
        {
            token.ThrowIfCancellationRequested();
            if (!IsComplexFieldMarkupElement(marker) || IsHiddenFloatingDrawingPayload(marker) ||
                IsInsideExcludedRevisionContainer(marker, markupMode)) continue;
            if (marker.Parent?.Name != WordprocessingNamespace + "r") return true;
            XElement? container = marker.Parent.Parent;
            while (container is not null && IsVisibleRunContainer(container, markupMode))
                container = container.Parent;
            if (container?.Name != WordprocessingNamespace + "p") return true;
            if (DocxSourceXml.FindFieldFlowOwner(container) is { } owner && inspected.Add(owner) &&
                ReadComplexFieldFlow(owner, markupMode, token).HasUnsupported) return true;
        }
        return false;
    }

    // A field can span projected paragraphs and generated page fragments.
    // A cell, nested story or intervening nonparagraph block ends that flow.
    private static ComplexFieldFlow ReadComplexFieldFlow(XElement owner, OoxPdfDocxMarkupMode markupMode,
        CancellationToken token, Action<XElement>? observeFieldDrawing = null)
    {
        ComplexFieldFlow? cached = null;
        foreach (var flow in owner.Annotations<ComplexFieldFlow>())
        {
            if (flow.Mode != markupMode) continue;
            if (observeFieldDrawing is null) return flow;
            cached = flow;
            break;
        }

        var fields = new List<DocxComplexFieldScanState>();
        var projections = new Dictionary<XElement, ComplexFieldProjection>();
        bool unsupported = false;
        foreach (var block in EnumerateRevisionScopedChildren(owner.Elements(), markupMode, token, ParagraphFlowBlocks))
        {
            if (block.Element.Name == WordprocessingNamespace + "p")
                ScanFieldChildren(block.Element);
            else
                FinishFlow();
        }
        FinishFlow();
        var result = new ComplexFieldFlow(markupMode, projections, unsupported);
        if (cached is null) owner.AddAnnotation(result);
        return result;

        void FinishFlow()
        {
            foreach (var field in fields)
            {
                token.ThrowIfCancellationRequested();
                projections.Add(field.Begin, new ComplexFieldProjection(Unclosed: true));
                if ((!field.HasSeparate || !field.HasCachedResult) && ResolveFieldPlaceholder(field.Instruction.ToString()) is null)
                    unsupported = true;
            }
            fields.Clear();
        }

        void ScanFieldChildren(XElement container)
        {
            foreach (XElement child in DocxSourceXml.StoredChildren(container))
            {
                token.ThrowIfCancellationRequested();
                if (child.Name == WordprocessingNamespace + "r")
                {
                    foreach (XElement part in child.Elements())
                    {
                        token.ThrowIfCancellationRequested();
                        if (observeFieldDrawing is not null && fields.Count != 0 && IsCachedFieldDrawing(part))
                            observeFieldDrawing(part);
                        unsupported |= ProcessComplexFieldRunChild(part, fields, projections, markupMode, token);
                    }
                }
                else if (fields.Count != 0 && IsFieldResultContent(child, token))
                {
                    // Equations live beside runs and share the active result.
                    ProcessComplexFieldRunChild(child, fields, projections, markupMode, token);
                }
                else if (IsVisibleRunContainer(child, markupMode) && !HasSimpleFieldPlaceholder(child))
                {
                    ScanFieldChildren(child);
                }
            }
        }
    }

    private static XElement CopyFieldAwareFragment(XElement source, IReadOnlyDictionary<XElement, ComplexFieldProjection>? projections)
    {
        var copy = new XElement(source);
        if (projections is not { Count: > 0 }) return copy;
        foreach (var (original, marker) in source.DescendantsAndSelf(WordprocessingNamespace + "fldChar")
                     .Zip(copy.DescendantsAndSelf(WordprocessingNamespace + "fldChar")))
            if (projections.TryGetValue(original, out var projection)) marker.AddAnnotation(projection);
        return copy;
    }

    private static DocxCounterFormat? ResolveCounterFormat(string? instruction, DocxFieldKind kind)
    {
        // A character-format switch is independent of the displayed number.
        // Keep the existing fallback for repeated or unknown switches.
        ReadOnlySpan<char> code = instruction.AsSpan();
        int switchIndex = code.IndexOf('\\');
        if (switchIndex < 0) return null;
        if (!UsesDefaultDynamicFieldFormatting(code[..switchIndex], kind))
            return DocxCounterFormat.Decimal;

        DocxCounterFormat? format = null;
        bool hasCharacterFormat = false;
        ReadOnlySpan<char> switches = code[switchIndex..];
        while (!switches.IsEmpty)
        {
            if (!TryReadGeneralFormattingSwitch(switches, out var token, out var remaining))
                return DocxCounterFormat.Decimal;
            switches = remaining;
            if (IsFieldCharacterFormat(token) && !hasCharacterFormat)
            {
                hasCharacterFormat = true;
                continue;
            }

            if (format is not null) return DocxCounterFormat.Decimal;
            format = token switch
            {
                "ROMAN" or "Roman" => DocxCounterFormat.RomanUpper,
                "roman" => DocxCounterFormat.RomanLower,
                "ALPHABETIC" => DocxCounterFormat.AlphabeticUpper,
                "alphabetic" => DocxCounterFormat.AlphabeticLower,
                _ when kind == DocxFieldKind.Page && token.Equals("ArabicDash", StringComparison.OrdinalIgnoreCase) => DocxCounterFormat.NumberInDash,
                _ when token.Equals("Arabic", StringComparison.OrdinalIgnoreCase) => DocxCounterFormat.Decimal,
                _ => null
            };
            if (format is null) return DocxCounterFormat.Decimal;
        }
        return format;
    }

    private static bool CanBindSectionPageTotal(string? instruction)
    {
        ReadOnlySpan<char> code = instruction.AsSpan();
        int firstSwitch = code.IndexOf('\\');
        ReadOnlySpan<char> opcode = firstSwitch < 0 ? code : code[..firstSwitch];
        if (!opcode.Trim().Equals("SECTIONPAGES", StringComparison.OrdinalIgnoreCase)) return false;
        if (firstSwitch < 0) return true;

        bool hasArabic = false, hasMergeFormat = false;
        ReadOnlySpan<char> switches = code[firstSwitch..];
        while (!switches.IsEmpty)
        {
            if (!TryReadGeneralFormattingSwitch(switches, out var token, out var remaining)) return false;
            if (!hasArabic && token.Equals("Arabic", StringComparison.OrdinalIgnoreCase)) hasArabic = true;
            else if (!hasMergeFormat && token.Equals("MERGEFORMAT", StringComparison.OrdinalIgnoreCase)) hasMergeFormat = true;
            else return false;
            switches = remaining;
        }
        return true;
    }

    private static bool TryReadGeneralFormattingSwitch(ReadOnlySpan<char> switches,
        out ReadOnlySpan<char> token, out ReadOnlySpan<char> remaining)
    {
        token = remaining = default;
        if (!switches.StartsWith("\\*", StringComparison.Ordinal)) return false;
        switches = switches[2..];
        int next = switches.IndexOf('\\');
        remaining = next < 0 ? default : switches[next..];
        token = (next < 0 ? switches : switches[..next]).Trim();
        if (token.Length >= 2 && token[0] == '"' && token[^1] == '"') token = token[1..^1];
        return true;
    }

    private static bool UsesDefaultDynamicFieldFormatting(ReadOnlySpan<char> instruction, DocxFieldKind kind) => kind switch
    {
        DocxFieldKind.Page => instruction.Trim().Equals("PAGE", StringComparison.OrdinalIgnoreCase),
        DocxFieldKind.NumPages => instruction.Trim().Equals("NUMPAGES", StringComparison.OrdinalIgnoreCase),
        _ => false
    };

    private static DocxFieldKind ResolveFieldKind(string? instruction, bool requireOpcodeTerminator = false)
    {
        ReadOnlySpan<char> trimmed = instruction.AsSpan().TrimStart();
        int length = 0;
        // A switch or whitespace can delimit the opcode. Other characters
        // are part of the token, so PAGE2 and NUMPAGES_ARCHIVE are stored fields.
        while (length < trimmed.Length && !char.IsWhiteSpace(trimmed[length]) && trimmed[length] != '\\')
        {
            length++;
        }
        if (requireOpcodeTerminator && length == trimmed.Length) return DocxFieldKind.Other;

        ReadOnlySpan<char> opcode = trimmed[..length];
        if (opcode.Equals("PAGE", StringComparison.OrdinalIgnoreCase)) return DocxFieldKind.Page;
        if (opcode.Equals("NUMPAGES", StringComparison.OrdinalIgnoreCase)) return DocxFieldKind.NumPages;
        return DocxFieldKind.Other;
    }

    private static string? ReadCharacterStyleId(XElement run) =>
        ReadCharacterStyleIdFromProperties(run.Element(WordprocessingNamespace + "rPr"));

    private static string? ReadCharacterStyleIdFromProperties(XElement? properties) =>
        (string?)properties?.Element(WordprocessingNamespace + "rStyle")?.Attribute(WordprocessingNamespace + "val");

    private static bool IsFieldInstructionText(XElement element) =>
        element.Name == WordprocessingNamespace + "instrText" ||
        element.Name == WordprocessingNamespace + "delInstrText";

    // Review uses the current opcode on a current field. A deleted field
    // shown in Review keeps the opcode it had before the deletion.
    private static bool UsesOriginalFieldInstruction(OoxPdfDocxMarkupMode mode, bool deletedField) =>
        mode == OoxPdfDocxMarkupMode.Original || deletedField;

    private static bool IncludesFieldInstruction(XElement instruction, bool usesOriginalInstruction, bool inserted) =>
        instruction.Name == WordprocessingNamespace + "delInstrText" ? usesOriginalInstruction : !usesOriginalInstruction || !inserted;

    private static bool IsComplexFieldMarkupElement(XElement element) =>
        element.Name == WordprocessingNamespace + "fldChar" || IsFieldInstructionText(element);

    // Math and pictures are result items, rather than ordinary w:r text children.
    // Both field forms and the diagnostic scan use this source-content rule.
    private static bool IsFieldResultContent(XElement element, CancellationToken token, bool inFieldResult = false) =>
        element.Name == MathNamespace + "oMath" || element.Name == MathNamespace + "oMathPara" ||
        ReadRunTextChild(element, token, inFieldResult).Length != 0 ||
        IsCachedFieldDrawing(element) &&
            element.Descendants().Any(content => content.Name == DrawingNamespace + "blip" || content.Name == VmlNamespace + "imagedata");

    private static bool IsCachedFieldDrawing(XElement element) =>
        element.Name == WordprocessingNamespace + "drawing" || element.Name == WordprocessingNamespace + "pict";

    private static bool IsCachedFieldNoteReference(XElement element) =>
        ResolveInlineReferenceKind(element) is DocxRelatedStoryKind.Footnote or DocxRelatedStoryKind.Endnote;

    private static bool FieldHasCachedResultContent(XElement field, CancellationToken token) =>
        field.Descendants().Any(element => IsFieldResultContent(element, token));

    // A closed IF without a separator has no cached result. Its nested
    // operand caches remain instructions. Restrict this fallback to a plain
    // run span so unsupported objects and changing source owners keep theirs.
    private static bool IsTextOnlyInstructionConditional(XElement begin, XElement end, string instruction, CancellationToken token)
    {
        ReadOnlySpan<char> code = instruction.AsSpan().TrimStart();
        XNamespace w = WordprocessingNamespace;
        if (code.Length < 3 || !code[..2].Equals("IF", StringComparison.OrdinalIgnoreCase) || !char.IsWhiteSpace(code[2]) ||
            begin.Parent is not { } first || end.Parent is not { } last ||
            first.Name != w + "r" || last.Name != w + "r" ||
            DocxSourceXml.FindStoredSourceOwner(first, token) is not { } paragraph || paragraph.Name != w + "p" ||
            DocxSourceXml.FindStoredSourceOwner(last, token) != paragraph) return false;

        bool hasNestedField = false;
        foreach (XElement run in DocxSourceXml.EnumerateAdjacentStoredContent(first, paragraph, token).Prepend(first))
        {
            if (run.Name != w + "r") return false;
            IEnumerable<XElement> children = run == first ? begin.ElementsAfterSelf() : run.Elements();
            foreach (XElement child in children)
            {
                token.ThrowIfCancellationRequested();
                if (child == end) return hasNestedField;
                if (child.Name == w + "fldChar")
                {
                    string? type = (string?)child.Attribute(w + "fldCharType");
                    if (type is not ("begin" or "separate" or "end")) return false;
                    hasNestedField |= type == "begin";
                }
                else if (child.Name != w + "instrText" && child.Name != w + "t" && child.Name != w + "rPr")
                    return false;
            }
        }
        return false;
    }

    private static bool ProcessComplexFieldRunChild(
        XElement child,
        List<DocxComplexFieldScanState> fields,
        Dictionary<XElement, ComplexFieldProjection> projections,
        OoxPdfDocxMarkupMode markupMode,
        CancellationToken token)
    {
        if (child.Name == WordprocessingNamespace + "fldChar")
        {
            string? fieldCharType = (string?)child.Attribute(WordprocessingNamespace + "fldCharType");
            if (string.Equals(fieldCharType, "begin", StringComparison.OrdinalIgnoreCase))
            {
                bool nestedInInstruction = fields.Count != 0 && !fields[^1].HasSeparate;
                bool deletedField = child.Ancestors(WordprocessingNamespace + "del").Any();
                fields.Add(new DocxComplexFieldScanState(child, new StringBuilder(), UsesOriginalFieldInstruction(markupMode, deletedField),
                    HasSeparate: false, HasCachedResult: false));
                return nestedInInstruction;
            }

            if (string.Equals(fieldCharType, "separate", StringComparison.OrdinalIgnoreCase))
            {
                if (fields.Count == 0)
                {
                    return true;
                }

                fields[^1] = fields[^1] with { HasSeparate = true };
                return false;
            }

            if (string.Equals(fieldCharType, "end", StringComparison.OrdinalIgnoreCase))
            {
                if (fields.Count == 0)
                {
                    return true;
                }

                var field = fields[^1];
                // A closed result may be intentionally empty. An instruction
                // without a result boundary is still unsupported.
                fields.RemoveAt(fields.Count - 1);
                string instruction = field.Instruction.ToString();
                DocxFieldKind kind = ResolveFieldKind(instruction);
                if (kind.IsDynamic())
                {
                    var format = ResolveCounterFormat(instruction, kind);
                    if (format is not null)
                        projections.Add(field.Begin, new ComplexFieldProjection(Unclosed: false, Format: format));
                }
                else if (fields.Count == 0 && !field.HasSeparate &&
                    IsTextOnlyInstructionConditional(field.Begin, child, instruction, token))
                {
                    projections.Add(field.Begin, new ComplexFieldProjection(Unclosed: false, SuppressInstructionOperandPaint: true));
                }
                return !field.HasSeparate && !kind.IsDynamic();
            }

            return true;
        }

        bool inFieldResult = fields.Count != 0 && fields[^1].HasSeparate;
        if (fields.Count != 0 && !inFieldResult && IsFieldInstructionText(child))
        {
            var field = fields[^1];
            bool inserted = field.UsesOriginalInstruction && child.Ancestors().Any(element =>
                element.Name == WordprocessingNamespace + "ins" || element.Name == WordprocessingNamespace + "moveTo");
            if (IncludesFieldInstruction(child, field.UsesOriginalInstruction, inserted))
                field.Instruction.Append((string?)child);
            return false;
        }

        if (fields.Count != 0 && IsFieldResultContent(child, token, inFieldResult))
        {
            for (int fieldIndex = 0; fieldIndex < fields.Count; fieldIndex++)
            {
                var field = fields[fieldIndex];
                if (field.HasSeparate && !field.HasCachedResult)
                    fields[fieldIndex] = field with { HasCachedResult = true };
            }
        }

        return false;
    }
}
