using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    // DOCX list and note counters share the same numeral content. Formatting
    // is resolved before font discovery, measurement and painting.
    private static string FormatNumberingCounter(int value, string? format) => format switch
    {
        "decimalZero" => value.ToString("D2", CultureInfo.InvariantCulture),
        "lowerRoman" when value is > 0 and <= 3999 => OoxNumbering.ToRomanUpper(value).ToLowerInvariant(),
        "upperRoman" when value is > 0 and <= 3999 => OoxNumbering.ToRomanUpper(value),
        "lowerLetter" when value > 0 => OoxNumbering.ToRepeatedAlphabetic(value, upper: false),
        "upperLetter" when value > 0 => OoxNumbering.ToRepeatedAlphabetic(value, upper: true),
        _ => value.ToString(CultureInfo.InvariantCulture)
    };

    // Formatting history does not insert a list boundary or consume a counter.
    // Other mark operations still need their own original/current timeline rule.
    private static bool TryGetNumberingMarkInsertion(IReadOnlyList<DocxRevisionInfo> revisions,
        CancellationToken token, out DocxRevisionInfo? insertion)
    {
        insertion = null;
        if (!DocxInlineContent.TryGetParagraphMarkFormattingRevision(revisions, token, out var formatting)) return false;
        DocxRevisionInfo? candidate = null;
        foreach (var revision in revisions)
        {
            token.ThrowIfCancellationRequested();
            if (ReferenceEquals(revision, formatting)) continue;
            if (candidate is not null || revision is not
                { Kind: DocxRevisionKind.Insertion, SourceElement: "ins", PropertyChangeFamily: null }) return false;
            candidate = revision;
        }
        insertion = candidate;
        return true;
    }

    private static DocxListLabel? CreateListLabel(
        (string NumberId, string AbstractId, int Level, DocxNumberingLevel Definition)? sourceNumbering,
        XElement? paragraphProperties, DocxNumberingSet numbering, DocxNumberingCounters counters, DocxStyleSet styles, string? paragraphStyleId, DocxTableCellStyle? tableCellStyle, DocxResolvedRunProperties paragraphMarkRun,
        bool trackOriginal, bool? originalIncluded, DocxRevisionInfo? markInsertion, bool paragraphRightToLeft)
    {
        if (sourceNumbering is not { } source) return null;
        var (numId, abstractId, level, numberingLevel) = source;

        DocxTextRunStyle labelStyle = ResolveListLabelStyle(numberingLevel.Style, paragraphProperties, styles, paragraphStyleId, tableCellStyle, paragraphMarkRun);
        bool counts = !numberingLevel.Format.Equals("bullet", StringComparison.OrdinalIgnoreCase);
        int? startOverride = numbering.StartOverrides.TryGetValue((numId, level), out int overriddenStart)
            ? overriddenStart : null;
        var change = counters.Visit(abstractId, numId, level, counts, startOverride,
            numberingLevel, numbering, trackOriginal, originalIncluded, markInsertion);
        string labelText = counts ? ResolveNumberingLevelText(numberingLevel, numId, abstractId, level, numbering, counters.Current)
            : numberingLevel.Text;
        return new DocxListLabel(labelText, numberingLevel.Format, numberingLevel.IgnoredLevelText ?? numberingLevel.Text,
            numberingLevel.Suffix, numId, level, numberingLevel.Indent, labelStyle)
        {
            NumberingChange = change,
            AbstractNumberId = abstractId,
            JustificationValue = numberingLevel.JustificationValue,
            RightToLeft = paragraphRightToLeft || numberingLevel.RightToLeft
        };
    }

    private static (string NumberId, string AbstractId, int Level, DocxNumberingLevel Definition)? ResolveParagraphNumbering(
        XElement? paragraphProperties, DocxResolvedParagraphProperties properties,
        string? paragraphStyleId, DocxStyleSet styles, DocxNumberingSet numbering, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        string? numId = properties.NumberingId;
        if (numId is null or "0" || !numbering.NumToAbstract.TryGetValue(numId, out string? abstractId))
        {
            return null;
        }
        int level = properties.NumberingLevel ?? 0;
        bool inheritedId = paragraphProperties?.Element(WordprocessingNamespace + "numPr")?
            .Element(WordprocessingNamespace + "numId")?.Attribute(WordprocessingNamespace + "val") is null;
        if (inheritedId && properties.NumberingLevel is null)
        {
            string definitionId = numbering.ResolveAbstractDefinition(abstractId);
            // The nearest applied paragraph style owns an associated level.
            // Reuse the same bounded/cycle-safe chain as other paragraph properties.
            // Ambiguous associations cannot manufacture a numbering owner.
            foreach (DocxStyle style in EnumerateStyleInheritance(paragraphStyleId, styles.ParagraphStyles).Reverse())
            {
                cancellationToken.ThrowIfCancellationRequested();
                int? associatedLevel = null;
                foreach (var candidate in numbering.Levels)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (candidate.Key.AbstractId != definitionId) continue;
                    DocxNumberingLevel definition = numbering.LevelOverrides.TryGetValue((numId, candidate.Key.Level), out var replacement)
                        && replacement.ParagraphStyleId is not null ? replacement : candidate.Value;
                    if (definition.ParagraphStyleId is not { } styleId || !styles.ParagraphStyles.TryGetValue(styleId, out var owner) ||
                        !ReferenceEquals(style, owner)) continue;
                    if (associatedLevel is not null) return null;
                    associatedLevel = candidate.Key.Level;
                }
                foreach (var candidate in numbering.LevelOverrides)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (candidate.Key.NumId != numId || numbering.Levels.ContainsKey((definitionId, candidate.Key.Level)) ||
                        candidate.Value.ParagraphStyleId is not { } styleId || !styles.ParagraphStyles.TryGetValue(styleId, out var owner) ||
                        !ReferenceEquals(style, owner)) continue;
                    if (associatedLevel is not null) return null;
                    associatedLevel = candidate.Key.Level;
                }
                if (associatedLevel is not { } selectedLevel) continue;
                level = selectedLevel;
                break;
            }
        }

        DocxNumberingLevel? numberingLevel = numbering.ResolveLevel(numId, abstractId, level);
        return numberingLevel is null ? null : (numId, abstractId, level, numberingLevel);
    }

    // One current/original timeline per story, shared with its tables. Concrete
    // IDs reference a definition's sequence; explicit starts apply on first use
    // in each timeline. Skipped inserted marks cannot consume original overrides.
    private sealed class DocxNumberingCounters
    {
        private readonly CounterTimeline current = new();
        public IReadOnlyDictionary<(string GroupId, int Level), int> Current => current.Values;
        private CounterTimeline? original;
        private Dictionary<string, DocxRevisionInfo>? triggers;
        private HashSet<string>? unsupportedOriginalGroups;

        public void RestartSection(IReadOnlySet<string>? groups, CancellationToken token)
        {
            if (groups is null) return;
            current.RestartSection(groups, token);
            original?.RestartSection(groups, token);
            foreach (string group in groups)
            {
                token.ThrowIfCancellationRequested();
                triggers?.Remove(group);
                unsupportedOriginalGroups?.Remove(group);
            }
        }

        public DocxNumberingChange? Visit(string groupId, string numId, int level, bool counts,
            int? startOverride, DocxNumberingLevel definition, DocxNumberingSet numbering,
            bool trackOriginal, bool? originalIncluded, DocxRevisionInfo? insertion)
        {
            if (trackOriginal)
            {
                if (originalIncluded is null)
                    (unsupportedOriginalGroups ??= new(StringComparer.Ordinal)).Add(groupId);
                else if (insertion is not null && unsupportedOriginalGroups?.Contains(groupId) != true)
                {
                    original ??= new(current);
                    (triggers ??= new(StringComparer.Ordinal))[groupId] = insertion;
                }
            }
            current.Visit(groupId, numId, level, counts, definition.Start, startOverride, numbering);
            if (!trackOriginal || original is null) return null;
            if (originalIncluded == true) original.Visit(groupId, numId, level, counts, definition.Start, startOverride, numbering);
            if (!counts || originalIncluded != true || unsupportedOriginalGroups?.Contains(groupId) == true ||
                triggers is null || !triggers.TryGetValue(groupId, out var trigger)) return null;
            string previous = ResolveNumberingLevelText(definition, numId, groupId, level, numbering, original.Values);
            string value = ResolveNumberingLevelText(definition, numId, groupId, level, numbering, current.Values);
            return previous == value ? null : new(previous, trigger);
        }

        private sealed class CounterTimeline
        {
            public Dictionary<(string GroupId, int Level), int> Values { get; }
            private HashSet<(string GroupId, string NumId, int Level)>? appliedOverrides;

            public CounterTimeline() => Values = new();
            public CounterTimeline(CounterTimeline source)
            {
                Values = new(source.Values);
                if (source.appliedOverrides is not null) appliedOverrides = new(source.appliedOverrides);
            }

            public void RestartSection(IReadOnlySet<string> groups, CancellationToken token)
            {
                // Dictionary removal preserves its enumerator on the supported runtimes.
                foreach (var key in Values.Keys)
                {
                    token.ThrowIfCancellationRequested();
                    if (groups.Contains(key.GroupId)) Values.Remove(key);
                }
                appliedOverrides?.RemoveWhere(item =>
                {
                    token.ThrowIfCancellationRequested();
                    return groups.Contains(item.GroupId);
                });
            }

            public void Visit(string groupId, string numId, int level, bool counts, int start, int? startOverride,
                DocxNumberingSet numbering)
            {
                if (counts)
                {
                    var key = (groupId, level);
                    int next = Values.TryGetValue(key, out int value) ? value + 1 : start;
                    if (startOverride is int explicitStart && (appliedOverrides ??= new()).Add((groupId, numId, level)))
                        next = explicitStart;
                    Values[key] = next;
                }

                var children = Values.Keys.Where(k => k.GroupId == groupId && Restarts(k.Level)).ToArray();
                foreach (var child in children) Values.Remove(child);
                if (children.Length != 0)
                    appliedOverrides?.RemoveWhere(item => item.GroupId == groupId && Restarts(item.Level));

                // The abstract level defines a one-based trigger. Word also
                // restarts on any higher level. Zero disables the restart.
                bool Restarts(int childLevel) => level <
                    (numbering.ResolveAbstractLevel(groupId, childLevel)?.RestartLevel ?? childLevel);
            }
        }
    }

    private const double WordListLabelFallbackPoints = 12d;

    private static DocxTextRunStyle ResolveListLabelStyle(DocxTextRunStyle levelStyle, XElement? paragraphProperties, DocxStyleSet styles, string? paragraphStyleId, DocxTableCellStyle? tableCellStyle, DocxResolvedRunProperties paragraphMarkRun)
    {
        // Independent Word controls: the level owns explicit typeface/weight/slant;
        // missing values inherit the resolved paragraph mark, including styles
        // and defaults. Formatting the first text run does not format a label.
        DocxRunFonts labelFonts = paragraphMarkRun.Fonts.Merge(levelStyle.Fonts);
        levelStyle = levelStyle with
        {
            FontFamily = levelStyle.FontFamily ?? paragraphMarkRun.FontFamily ??
                (labelFonts == DocxRunFonts.Empty ? "Times New Roman" : null),
            Fonts = labelFonts,
            Bold = levelStyle.Bold ?? paragraphMarkRun.Bold ?? false,
            Italic = levelStyle.Italic ?? paragraphMarkRun.Italic ?? false,
            AllCaps = levelStyle.AllCaps ?? paragraphMarkRun.AllCaps ?? false
        };
        // Word sizes the label from the numbering level, paragraph mark, inherited
        // paragraph or cell style, and document defaults. Body run sizes are separate.
        if (levelStyle.FontSize is not null)
        {
            return levelStyle;
        }

        XElement? markRunProperties = paragraphProperties?.Element(WordprocessingNamespace + "rPr");
        if (ReadRunSize(markRunProperties?.Element(WordprocessingNamespace + "sz")) is { } markSize)
        {
            return levelStyle with { FontSize = markSize };
        }

        double? styleSize = tableCellStyle?.Run.FontSize;
        foreach (DocxStyle paragraphStyle in EnumerateStyleInheritance(paragraphStyleId ?? "Normal", styles.ParagraphStyles))
        {
            styleSize = paragraphStyle.Run.FontSize ?? styleSize;
        }

        return levelStyle with { FontSize = styleSize ?? styles.RunDefaults.FontSize ?? WordListLabelFallbackPoints };
    }

    private static string ResolveNumberingLevelText(DocxNumberingLevel definition, string numId,
        string groupId, int currentLevel, DocxNumberingSet numbering,
        IReadOnlyDictionary<(string GroupId, int Level), int> counters)
    {
        string resolved = definition.Text;
        for (int level = 0; level < 9 && level <= currentLevel; level++)
        {
            string token = "%" + (level + 1).ToString(CultureInfo.InvariantCulture);
            if (!resolved.Contains(token, StringComparison.Ordinal)) continue;
            // Each reference owns its effective format, including concrete
            // overrides. Word keeps suppressed counters empty in legal numbering.
            string format = numbering.ResolveLevel(numId, groupId, level)?.Format ?? "decimal";
            string value = format == "none" ? string.Empty : FormatNumberingCounter(
                counters.TryGetValue((groupId, level), out int counter) ? counter : 0,
                definition.IsLegal ? "decimal" : format);
            resolved = resolved.Replace(token, value, StringComparison.Ordinal);
        }
        return resolved;
    }

    private static DocxNumberingSet LoadNumbering(OoxPackage package, string documentPartName, DocxFontCatalog fontCatalog,
        DocxStyleSet styles, CancellationToken cancellationToken,
        Action<OoxPdfDiagnostic>? diagnosticSink, HashSet<string> warnedParts, IMemoryReservation? modelStorage = null)
    {
        XDocument? numberingXml = LoadRelatedXmlPart(package, documentPartName, NumberingRelationshipType,
            out _, cancellationToken, diagnosticSink, warnedParts, modelStorage);
        if (numberingXml?.Root is not { } numberingRoot) return DocxNumberingSet.Empty;
        var numberingStyles = styles.NumberingStyles;
        var levels = new Dictionary<(string AbstractId, int Level), DocxNumberingLevel>();
        var canonicalAbstractIds = new Dictionary<string, string>(StringComparer.Ordinal);
        var firstDefinitionByNsid = new Dictionary<uint, string>();
        HashSet<string>? sectionRestartGroups = null;
        bool hasStyleAliases = false;
        foreach (XElement abstractNum in numberingRoot.Elements(WordprocessingNamespace + "abstractNum"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            string? abstractId = OoxXml.NormalizeDecimalId((string?)abstractNum.Attribute(WordprocessingNamespace + "abstractNumId"));
            if (abstractId is null)
            {
                continue;
            }

            // Word treats matching valid NSIDs as one definition, including
            // zero/case variants. The first XML definition owns both formatting
            // and counter identity, independently of first paragraph reference.
            string? nsid = (string?)abstractNum.Element(WordprocessingNamespace + "nsid")?.Attribute(WordprocessingNamespace + "val");
            string canonicalId = abstractId;
            if (nsid is { Length: 8 } && uint.TryParse(nsid, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out uint identity))
            {
                if (!firstDefinitionByNsid.TryAdd(identity, abstractId)) canonicalId = firstDefinitionByNsid[identity];
            }
            canonicalAbstractIds[abstractId] = canonicalId;
            hasStyleAliases |= numberingStyles is not null &&
                abstractNum.Element(WordprocessingNamespace + "numStyleLink") is not null;
            if (canonicalId == abstractId && OoxBoolean.IsTrue((string?)abstractNum.Attribute(Office2012WordNamespace + "restartNumberingAfterBreak")))
                (sectionRestartGroups ??= new(StringComparer.Ordinal)).Add(abstractId);

            foreach (XElement level in abstractNum.Elements(WordprocessingNamespace + "lvl"))
            {
                cancellationToken.ThrowIfCancellationRequested();
                int levelIndex = level.Attribute(WordprocessingNamespace + "ilvl") is { } ilvl
                    ? int.Parse(ilvl.Value, CultureInfo.InvariantCulture)
                    : 0;
                int? restart = ReadNumberingRestart(level, levelIndex);
                levels[(abstractId, levelIndex)] = ReadNumberingLevel(level, levelIndex, fontCatalog, styles.RunThemeColors, restart);
            }
        }

        var numToAbstract = new Dictionary<string, string>(StringComparer.Ordinal);
        var startOverrides = new Dictionary<(string NumId, int Level), int>();
        var levelOverrides = new Dictionary<(string NumId, int Level), DocxNumberingLevel>();
        foreach (XElement num in numberingRoot.Elements(WordprocessingNamespace + "num"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            string? numId = OoxXml.NormalizeDecimalId((string?)num.Attribute(WordprocessingNamespace + "numId"));
            string? abstractId = OoxXml.NormalizeDecimalId((string?)num.Element(WordprocessingNamespace + "abstractNumId")?.Attribute(WordprocessingNamespace + "val"));
            if (numId is not null && abstractId is not null)
            {
                numToAbstract[numId] = canonicalAbstractIds.GetValueOrDefault(abstractId, abstractId);
            }

            if (numId is null)
            {
                continue;
            }

            foreach (XElement overrideLevel in num.Elements(WordprocessingNamespace + "lvlOverride"))
            {
                cancellationToken.ThrowIfCancellationRequested();
                int levelIndex = overrideLevel.Attribute(WordprocessingNamespace + "ilvl") is { } ilvl
                    ? int.Parse(ilvl.Value, CultureInfo.InvariantCulture)
                    : 0;
                if (overrideLevel.Element(WordprocessingNamespace + "startOverride")?.Attribute(WordprocessingNamespace + "val") is { } startValue)
                {
                    startOverrides[(numId, levelIndex)] = int.Parse(startValue.Value, CultureInfo.InvariantCulture);
                }

                XElement? concreteLevel = overrideLevel.Element(WordprocessingNamespace + "lvl");
                if (concreteLevel is not null)
                {
                    levelOverrides[(numId, levelIndex)] = ReadNumberingLevel(concreteLevel, levelIndex, fontCatalog, styles.RunThemeColors);
                }
            }
        }

        var aliases = hasStyleAliases
            ? ResolveNumberingStyleAliases(numberingRoot, numberingStyles!, canonicalAbstractIds, sectionRestartGroups, cancellationToken)
            : null;
        return new DocxNumberingSet(numToAbstract, levels, startOverrides, levelOverrides, sectionRestartGroups)
        {
            NumberingStyleAliases = aliases
        };
    }

    private static Dictionary<string, string>? ResolveNumberingStyleAliases(XElement numberingRoot,
        IReadOnlyDictionary<string, string?> styles, IReadOnlyDictionary<string, string> canonicalAbstractIds,
        IReadOnlySet<string>? sectionRestartGroups, CancellationToken token)
    {
        var abstracts = numberingRoot.Elements(WordprocessingNamespace + "abstractNum")
            .ToLookup(element => ReadId(element, "abstractNumId"));
        var numbers = numberingRoot.Elements(WordprocessingNamespace + "num")
            .ToLookup(element => ReadId(element, "numId"));
        Dictionary<string, string>? result = null;
        foreach (var group in abstracts)
        {
            token.ThrowIfCancellationRequested();
            if (group.Key is not { } aliasId || UniqueNumberingElement(group) is not { } alias ||
                canonicalAbstractIds.GetValueOrDefault(aliasId) != aliasId ||
                alias.Element(WordprocessingNamespace + "lvl") is not null ||
                alias.Element(WordprocessingNamespace + "styleLink") is not null ||
                ReadValue(alias, "numStyleLink") is not { } styleId ||
                !styles.TryGetValue(styleId, out string? numberId) || numberId is null ||
                UniqueNumberingElement(numbers[numberId]) is not { } number ||
                number.Element(WordprocessingNamespace + "lvlOverride") is not null ||
                ReadTarget(number) is not { } ownerId || canonicalAbstractIds.GetValueOrDefault(ownerId) != ownerId ||
                // A restart authored on the target would need a separate section-cascade decision.
                sectionRestartGroups?.Contains(ownerId) == true ||
                UniqueNumberingElement(abstracts[ownerId]) is not { } owner ||
                owner.Element(WordprocessingNamespace + "lvl") is null ||
                owner.Element(WordprocessingNamespace + "numStyleLink") is not null ||
                ReadValue(owner, "styleLink") != styleId)
                continue;

            // Share the resolved definition only. The outer concrete ID and
            // abstract counter/section identity still own the list sequence.
            (result ??= new(StringComparer.Ordinal)).Add(aliasId, ownerId);
        }
        return result;

        string? ReadId(XElement element, string name)
        {
            token.ThrowIfCancellationRequested();
            return OoxXml.NormalizeDecimalId((string?)element.Attribute(WordprocessingNamespace + name));
        }

        static string? ReadTarget(XElement number) => OoxXml.NormalizeDecimalId(ReadValue(number, "abstractNumId"));
        static string? ReadValue(XElement parent, string name) =>
            (string?)UniqueNumberingElement(parent, name)?.Attribute(WordprocessingNamespace + "val");
    }

    private static XElement? UniqueNumberingElement(XElement? parent, string name) =>
        parent is null ? null : UniqueNumberingElement(parent.Elements(WordprocessingNamespace + name));

    private static XElement? UniqueNumberingElement(IEnumerable<XElement> elements)
    {
        using var iterator = elements.GetEnumerator();
        if (!iterator.MoveNext()) return null;
        XElement first = iterator.Current;
        return iterator.MoveNext() ? null : first;
    }

    // Word accepts restart values from zero through seven and ignores this
    // property in concrete level overrides. An ineligible trigger uses the default.
    private static int? ReadNumberingRestart(XElement level, int levelIndex) =>
        int.TryParse((string?)level.Element(WordprocessingNamespace + "lvlRestart")?.Attribute(WordprocessingNamespace + "val"),
            NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) &&
        value is >= 0 and <= 7 && value <= levelIndex ? value : null;

    private static DocxNumberingLevel ReadNumberingLevel(XElement level, int levelIndex, DocxFontCatalog fontCatalog,
        IReadOnlyDictionary<string, string>? runThemeColors, int? restart = null)
    {
        int start = level.Element(WordprocessingNamespace + "start")?.Attribute(WordprocessingNamespace + "val") is { } startValue
            ? int.Parse(startValue.Value, CultureInfo.InvariantCulture)
            : 1;
        string format = (string?)level.Element(WordprocessingNamespace + "numFmt")?.Attribute(WordprocessingNamespace + "val") ?? "decimal";
        bool bullet = format.Equals("bullet", StringComparison.OrdinalIgnoreCase);
        XElement? levelText = level.Element(WordprocessingNamespace + "lvlText");
        string? authoredText = (string?)levelText?.Attribute(WordprocessingNamespace + "val");
        string text = authoredText ?? (OoxBoolean.IsTrue((string?)levelText?.Attribute(WordprocessingNamespace + "null"))
            ? string.Empty : bullet ? "\u2022" : "%" + (levelIndex + 1) + ".");
        string suffix = (string?)level.Element(WordprocessingNamespace + "suff")?.Attribute(WordprocessingNamespace + "val") ?? "tab";
        DocxTextRunStyle style = ReadTextRunStyle(level.Element(WordprocessingNamespace + "rPr"), runThemeColors);
        // Word ignores a whole numbered marker that references a deeper level.
        // Bullet templates are literal. Keep the ignored template for inspection.
        bool ignore = !bullet && ReferencesDeeperNumberingLevel(text, levelIndex);
        string mappedText = ResolveNumberingSymbolText(text, style, fontCatalog);
        return new DocxNumberingLevel(format, ignore ? string.Empty : mappedText, suffix, start, ReadNumberingIndent(level), style)
        {
            JustificationValue = (string?)level.Element(WordprocessingNamespace + "lvlJc")?.Attribute(WordprocessingNamespace + "val"),
            RightToLeft = ReadOnOff(level.Element(WordprocessingNamespace + "pPr")?.Element(WordprocessingNamespace + "bidi")) == true,
            ParagraphStyleId = (string?)level.Element(WordprocessingNamespace + "pStyle")?.Attribute(WordprocessingNamespace + "val"),
            IsLegal = ReadOnOff(level.Element(WordprocessingNamespace + "isLgl")) == true,
            RestartLevel = restart,
            IgnoredLevelText = ignore ? mappedText : null
        };
    }

    private static bool ReferencesDeeperNumberingLevel(string text, int level)
    {
        for (int i = 0; i < text.Length - 1; i++)
            if (text[i] == '%' && text[i + 1] is >= '1' and <= '9' && text[i + 1] - '1' > level)
                return true;
        return false;
    }

    private static string ResolveNumberingSymbolText(string text, DocxTextRunStyle style, DocxFontCatalog fontCatalog)
    {
        return UsesSymbolCharset(style, fontCatalog) ? MapSymbolCharsetText(text) : text;
    }

    private static bool UsesSymbolCharset(DocxTextRunStyle style, DocxFontCatalog fontCatalog)
    {
        string? family = FirstNonEmpty(style.Fonts.Ascii, style.Fonts.HighAnsi, style.FontFamily, style.Fonts.ComplexScript);
        if (family is null)
        {
            return false;
        }

        DocxFontTableEntry? entry = fontCatalog.Entries
            .FirstOrDefault(item => item.Name.Equals(family, StringComparison.OrdinalIgnoreCase));
        return entry?.CharsetValue is { } charset &&
            (charset.Equals("02", StringComparison.OrdinalIgnoreCase) || charset.Equals("2", StringComparison.OrdinalIgnoreCase));
    }

    private static string MapSymbolCharsetText(string text)
    {
        Span<char> mapped = text.Length <= 256
            ? stackalloc char[text.Length]
            : new char[text.Length];
        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            mapped[i] = ch <= 0x00FF ? (char)(0xF000 + ch) : ch;
        }

        return new string(mapped);
    }

    private sealed record DocxNumberingSet(
        IReadOnlyDictionary<string, string> NumToAbstract,
        IReadOnlyDictionary<(string AbstractId, int Level), DocxNumberingLevel> Levels,
        IReadOnlyDictionary<(string NumId, int Level), int> StartOverrides,
        IReadOnlyDictionary<(string NumId, int Level), DocxNumberingLevel> LevelOverrides,
        IReadOnlySet<string>? SectionRestartGroups)
    {
        public IReadOnlyDictionary<string, string>? NumberingStyleAliases { get; init; }

        public string ResolveAbstractDefinition(string abstractId) =>
            NumberingStyleAliases?.GetValueOrDefault(abstractId) ?? abstractId;

        public DocxNumberingLevel? ResolveAbstractLevel(string abstractId, int level) =>
            Levels.GetValueOrDefault((ResolveAbstractDefinition(abstractId), level));

        public DocxNumberingLevel? ResolveLevel(string numId, string abstractId, int level) =>
            LevelOverrides.TryGetValue((numId, level), out var concrete) ? concrete : ResolveAbstractLevel(abstractId, level);

        public static DocxNumberingSet Empty { get; } = new(
            new Dictionary<string, string>(),
            new Dictionary<(string AbstractId, int Level), DocxNumberingLevel>(),
            new Dictionary<(string NumId, int Level), int>(),
            new Dictionary<(string NumId, int Level), DocxNumberingLevel>(),
            SectionRestartGroups: null);
    }

    private sealed record DocxNumberingLevel(string Format, string Text, string Suffix, int Start, DocxNumberingIndent Indent, DocxTextRunStyle Style)
    {
        public string? ParagraphStyleId { get; init; }
        public bool IsLegal { get; init; }
        public int? RestartLevel { get; init; }
        public string? IgnoredLevelText { get; init; }
        public string? JustificationValue { get; init; }
        public bool RightToLeft { get; init; }
    }

    private static DocxNumberingIndent ReadNumberingIndent(XElement level)
    {
        XElement? properties = level.Element(WordprocessingNamespace + "pPr");
        DocxParagraphIndent indent = ReadParagraphIndent(properties);
        XElement? numberingTab = properties
            ?.Element(WordprocessingNamespace + "tabs")
            ?.Elements(WordprocessingNamespace + "tab")
            .FirstOrDefault(tab => string.Equals(
                (string?)tab.Attribute(WordprocessingNamespace + "val"),
                "num",
                StringComparison.OrdinalIgnoreCase));
        return new DocxNumberingIndent(
            indent.LeftPoints,
            indent.RightPoints,
            indent.FirstLinePoints,
            indent.HangingPoints,
            ReadTwipsAttribute(numberingTab, WordprocessingNamespace + "pos", allowNegativeMeasure: true),
            indent.LeftValue,
            indent.RightValue,
            indent.FirstLineValue,
            indent.HangingValue);
    }
}
