using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    private sealed record DocxBodySectionSettings(
        DocxDocumentSettings Settings, bool Footnotes, bool Endnotes);

    private sealed class DocxNoteReferenceCounters
    {
        private readonly Dictionary<DocxRelatedStoryKind, int> _current = [];
        private readonly Dictionary<DocxRelatedStoryKind, int> _offsets = [];

        public void EnterSection(DocxBodySectionSettings section)
        {
            Enter(DocxRelatedStoryKind.Footnote, section.Footnotes, section.Settings.FootnoteReferenceSettings);
            Enter(DocxRelatedStoryKind.Endnote, section.Endnotes, section.Settings.EndnoteReferenceSettings);
        }

        private void Enter(DocxRelatedStoryKind kind, bool admitted, DocxNoteReferenceSettings settings)
        {
            if (admitted)
            {
                _current.TryGetValue(kind, out int current);
                _offsets[kind] = settings.NumberRestartValue == "eachSect" ? current : 0;
            }
        }

        public int Next(DocxRelatedStoryKind kind, DocxNoteReferenceSettings settings)
        {
            _current.TryGetValue(kind, out int current);
            if (_offsets.TryGetValue(kind, out int offset))
            {
                // Office applies the current section's start to an occurrence index,
                // not to the previous section's visible number. Continuous numbering
                // counts earlier notes even when those sections restarted their labels.
                _current[kind] = current + 1;
                return (settings.NumberStart ?? 1) + current - offset;
            }

            int next = current == 0 ? settings.NumberStart ?? 1 : current + 1;
            _current[kind] = next;
            return next;
        }
    }

    private static IReadOnlyDictionary<XElement, DocxBodySectionSettings> ResolveBodySectionSettings(
        XDocument document, DocxDocumentSettings settings, DocxDocumentSettings fallback, DocxStyleSet styles,
        OoxPdfDocxMarkupMode markupMode, CancellationToken cancellationToken)
    {
        var result = new Dictionary<XElement, DocxBodySectionSettings>();
        var word = Ooxml.OoxNamespaces.WordprocessingNamespace;
        XName sectionName = word + "sectPr";
        XName sectionChangeName = word + "sectPrChange";
        XName importedContentName = word + "altChunk";
        XElement? body = document.Root?.Element(word + "body");
        if (body is null) return result;
        XElement? terminal = body.Elements().LastOrDefault();
        if (terminal?.Name != sectionName) terminal = null;
        HashSet<XElement>? revisedParagraphs = null;
        foreach (XElement element in body.Descendants())
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (element.Name == sectionChangeName) return result;
            if (!DocxSourceXml.IsRevisionContainer(element)) continue;
            if (!IsSelectedCounterNeutralRevision(element) ||
                DocxSourceXml.FindInlineSourceOwner(element, cancellationToken, includeHyperlinks: true) is not { } paragraph ||
                paragraph.Name != word + "p")
                return result;
            (revisedParagraphs ??= []).Add(paragraph);
        }

        var sections = new List<(XElement? First, XElement? Properties)>();
        XElement? first = null;
        // Use the same original block owners as body reading through transparent
        // containers. Unexpanded imports and section history retain the fallback.
        foreach (var scope in EnumerateRevisionScopedChildren(body.Elements(), markupMode, cancellationToken,
                     [word + "p", word + "tbl", sectionName, importedContentName]))
        {
            XElement child = scope.Element;
            if (child.Name == importedContentName || child.Name == sectionName && child != terminal)
                return result;

            if (revisedParagraphs is { Count: > 0 } pending)
            {
                if (child.Name == word + "tbl")
                    RemoveRevisedCellParagraphs(child, pending, [word + "tr"], [word + "tc"], [word + "p", word + "tbl"]);
                else
                    pending.Remove(child);
            }
            if (child.Name != sectionName) first ??= child;
            XElement? properties = child == terminal ? child : child.Element(word + "pPr")?.Element(sectionName);
            if (properties is not null)
            {
                sections.Add((first, properties));
                first = null;
            }
        }
        // A certified revision still needs a selected body owner. Keep the
        // fallback for paragraphs in unstored content or unrelated stories.
        if (sections.Count == 0 || revisedParagraphs is { Count: > 0 } ||
            !document.Descendants(sectionName).SequenceEqual(sections.Select(s => s.Properties)))
        {
            return result;
        }

        // An implicit final section has the same note defaults as an empty
        // terminal sectPr. It never replaces an authored section in the census.
        if (terminal is null && first is not null) sections.Add((first, null));

        bool footnotes = Admits("footnotePr", settings.FootnoteReferenceSettings);
        bool endnotes = Admits("endnotePr", settings.EndnoteReferenceSettings);
        foreach ((XElement? start, XElement? properties) in sections)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (start is null) continue;
            result.Add(start, new DocxBodySectionSettings(settings with
            {
                BodyCharacterMetrics = ReadBodyCharacterMetrics(properties, styles),
                FootnoteReferenceSettings = footnotes ? Effective(properties, "footnotePr", settings.FootnoteReferenceSettings) : fallback.FootnoteReferenceSettings,
                EndnoteReferenceSettings = endnotes ? Effective(properties, "endnotePr", settings.EndnoteReferenceSettings) : fallback.EndnoteReferenceSettings,
            }, footnotes, endnotes));
        }
        return result;

        void RemoveRevisedCellParagraphs(XElement table, HashSet<XElement> pending,
            XName[] rowNames, XName[] cellNames, XName[] blockNames)
        {
            foreach (var row in EnumerateRevisionScopedChildren(table.Elements(), markupMode, cancellationToken, rowNames))
            {
                if (!IsIncludedTableRow(row.Element, markupMode, cancellationToken)) continue;
                foreach (var cell in EnumerateRevisionScopedChildren(row.Element.Elements(), markupMode, cancellationToken, cellNames))
                {
                    if (cell.Element.Element(word + "tcPr")?.Elements().Any(property =>
                        RevisionKind(property) is not null || property.Name == word + "cellMerge") == true) continue;
                    foreach (var block in EnumerateRevisionScopedChildren(cell.Element.Elements(), markupMode, cancellationToken, blockNames))
                    {
                        if (block.Element.Name == word + "p") pending.Remove(block.Element);
                        else RemoveRevisedCellParagraphs(block.Element, pending, rowNames, cellNames, blockNames);
                        if (pending.Count == 0) return;
                    }
                }
            }
        }

        bool IsSelectedCounterNeutralRevision(XElement revision)
        {
            // Selected literal runs keep their paragraph owner and contribute
            // no automatic note occurrences to the section.
            bool originalDeletion = markupMode == OoxPdfDocxMarkupMode.Original && revision.Name == word + "del";
            if (!originalDeletion && (markupMode != OoxPdfDocxMarkupMode.Final || revision.Name != word + "ins"))
                return false;
            XName literalText = word + (originalDeletion ? "delText" : "t");
            foreach (XElement run in revision.Elements())
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (run.Name != word + "r") return false;
                XElement? first = run.Elements().FirstOrDefault();
                if (first?.Name == word + "rPr") first = first.ElementsAfterSelf().FirstOrDefault();
                if (first is null) continue;

                if (originalDeletion && (first.Name == word + "footnoteReference" || first.Name == word + "endnoteReference"))
                {
                    // An Original custom mark does not consume a counter. Its
                    // own paint and navigation validation still applies.
                    if (first.HasElements || !OoxBoolean.IsTrue((string?)first.Attribute(word + "customMarkFollows")) ||
                        first.ElementsAfterSelf().FirstOrDefault() is not { } marker ||
                        !IsLiteralText(marker) || marker.ElementsAfterSelf().Any())
                        return false;
                    continue;
                }

                foreach (XElement child in first.ElementsAfterSelf().Prepend(first))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!IsLiteralText(child)) return false;
                }
            }
            return true;

            bool IsLiteralText(XElement child) => child.Name == literalText && !child.HasElements;
        }

        bool Admits(string name, DocxNoteReferenceSettings authored) =>
            // Document restart metadata does not supply omitted section values.
            // Section eachPage still requires rendered page ownership and keeps
            // the existing fallback below; document eachPage is not that request.
            authored.HasKnownNumberRestart &&
            sections.All(s =>
            {
                DocxNoteReferenceSettings section = ReadNoteReferenceSettings(s.Properties?.Element(word + name));
                return (section.NumberRestartValue is null or "continuous" or "eachSect") &&
                    (section.NumberStartValue is null || section.HasSupportedNumberStart) &&
                    (section.NumberFormatValue is null || section.HasSupportedNumberFormat);
            });

        DocxNoteReferenceSettings Effective(XElement? properties, string name, DocxNoteReferenceSettings authored)
        {
            DocxNoteReferenceSettings section = ReadNoteReferenceSettings(properties?.Element(word + name));
            return authored with
            {
                NumberStartValue = section.NumberStartValue,
                NumberStart = section.NumberStart,
                NumberFormatValue = section.NumberFormatValue,
                NumberRestartValue = section.NumberRestartValue,
            };
        }
    }

    private static DocxDocumentSettings ResolveSingleSectionNoteReferenceSettings(
        XDocument document, DocxDocumentSettings settings)
    {
        XElement[] sections = document.Descendants(Ooxml.OoxNamespaces.WordprocessingNamespace + "sectPr").Take(2).ToArray();
        if (sections.Length != 1)
        {
            return settings;
        }

        // Preserve the prior single-section partial overrides when the bounded
        // section-occurrence policy is unavailable. This fallback never resets
        // counters or resolves multiple sections.
        return settings with
        {
            FootnoteReferenceSettings = Apply(settings.FootnoteReferenceSettings, "footnotePr"),
            EndnoteReferenceSettings = Apply(settings.EndnoteReferenceSettings, "endnotePr"),
        };

        DocxNoteReferenceSettings Apply(DocxNoteReferenceSettings authored, string name)
        {
            DocxNoteReferenceSettings section = ReadNoteReferenceSettings(
                sections[0].Element(Ooxml.OoxNamespaces.WordprocessingNamespace + name));
            if (section.NumberRestartValue is not (null or "continuous"))
            {
                return authored;
            }
            bool hasStart = section.NumberStart is > 0;
            bool hasFormat = section.HasSupportedNumberFormat;
            // Admit omitted or supported section properties only. Malformed starts,
            // unsupported formats and document restart requests keep the previous
            // partial override behavior, including its authored-property fallback.
            bool useSectionDefaults = (section.NumberStartValue is null || hasStart) &&
                (section.NumberFormatValue is null || hasFormat) &&
                authored.NumberRestartValue is null or "continuous";

            return authored with
            {
                NumberStartValue = hasStart ? section.NumberStartValue : useSectionDefaults ? null : authored.NumberStartValue,
                NumberStart = hasStart ? section.NumberStart : useSectionDefaults ? null : authored.NumberStart,
                NumberFormatValue = hasFormat ? section.NumberFormatValue : useSectionDefaults ? null : authored.NumberFormatValue,
            };
        }
    }
}
