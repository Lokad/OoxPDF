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
    private static DocxStyleSet LoadStyles(OoxPackage package, string documentPartName,
        IReadOnlyDictionary<string, string>? runThemeColors, CancellationToken cancellationToken, IMemoryReservation? modelStorage)
    {
        // The feature preflight diagnoses the same cached style part in source order.
        XDocument? stylesXml = LoadRelatedXmlPart(package, documentPartName, StylesRelationshipType,
            out _, cancellationToken, modelStorage: modelStorage);
        if (stylesXml is null)
            return runThemeColors is null ? DocxStyleSet.Empty : DocxStyleSet.Empty with { RunThemeColors = runThemeColors };
        XElement? defaultProperties = stylesXml.Root?.Element(WordprocessingNamespace + "docDefaults");
        XElement? runDefaultOwner = defaultProperties?.Element(WordprocessingNamespace + "rPrDefault");
        DocxResolvedRunProperties runDefaults = ReadRunProperties(runDefaultOwner?.Element(WordprocessingNamespace + "rPr"), runThemeColors);
        // Default-owner presence has semantics even for an empty rPrDefault.
        // Put its implicit size beneath table/style/direct inheritance once,
        // so body, cell and story readers resolve the same source cascade.
        if (runDefaultOwner is not null && runDefaults.FontSize is null)
            runDefaults = runDefaults with { FontSize = DocxDefaults.OwnedRunDefaultFontSizePoints };
        // Word uses single spacing for an unspecified line when pPrDefault is present, even when empty.
        XElement? paragraphDefaultOwner = defaultProperties?.Element(WordprocessingNamespace + "pPrDefault");
        DocxResolvedParagraphProperties paragraphDefaults = ReadParagraphProperties(
            paragraphDefaultOwner?.Element(WordprocessingNamespace + "pPr"), runThemeColors);

        var paragraphStyles = new Dictionary<string, DocxStyle>(StringComparer.Ordinal);
        var characterStyles = new Dictionary<string, DocxStyle>(StringComparer.Ordinal);
        var tableStyles = new Dictionary<string, DocxTableStyle>(StringComparer.Ordinal);
        Dictionary<string, string?>? numberingStyles = null;
        string? defaultTableStyleId = null;
        var defaultParagraphStyleIds = new List<string>();
        foreach (XElement style in stylesXml.Root?.Elements(WordprocessingNamespace + "style") ?? [])
        {
            cancellationToken.ThrowIfCancellationRequested();
            string? styleId = (string?)style.Attribute(WordprocessingNamespace + "styleId");
            string? type = (string?)style.Attribute(WordprocessingNamespace + "type");
            if (string.IsNullOrWhiteSpace(styleId))
            {
                continue;
            }

            if (type is "paragraph" or "character")
            {
                var parsed = new DocxStyle(
                    (string?)style.Element(WordprocessingNamespace + "basedOn")?.Attribute(WordprocessingNamespace + "val"),
                    ReadParagraphProperties(style.Element(WordprocessingNamespace + "pPr"), runThemeColors, includeNumberingLevel: false),
                    ReadRunProperties(style.Element(WordprocessingNamespace + "rPr"), runThemeColors));
                if (type == "paragraph")
                {
                    paragraphStyles[styleId] = parsed;
                    if (OoxBoolean.ParseAttribute(style, WordprocessingNamespace + "default", false))
                    {
                        defaultParagraphStyleIds.Add(styleId);
                    }
                }
                else
                {
                    characterStyles[styleId] = parsed;
                }
            }
            else if (type == "table")
            {
                tableStyles[styleId] = ReadTableStyle(style, runThemeColors);
                if (OoxBoolean.ParseAttribute(style, WordprocessingNamespace + "default", false))
                {
                    defaultTableStyleId = styleId;
                }
            }
            else if (type == "numbering")
            {
                XElement? properties = UniqueNumberingElement(style, "pPr");
                XElement? numberProperties = UniqueNumberingElement(properties, "numPr");
                string? numId = OoxXml.NormalizeDecimalId((string?)UniqueNumberingElement(numberProperties, "numId")
                    ?.Attribute(WordprocessingNamespace + "val"));
                bool directNumber = numId is { Length: > 0 } && numId != "0" && numId.All(char.IsAsciiDigit) &&
                    style.Element(WordprocessingNamespace + "basedOn") is null;
                numberingStyles ??= new(StringComparer.Ordinal);
                if (!numberingStyles.TryAdd(styleId, directNumber ? numId : null))
                    numberingStyles[styleId] = null;
            }
        }

        IReadOnlyDictionary<string, DocxTableStyle> resolvedTableStyles = ResolveTableStyles(tableStyles);
        DocxTableStyle? defaultTableStyle = defaultTableStyleId is not null && resolvedTableStyles.TryGetValue(defaultTableStyleId, out DocxTableStyle? resolvedDefault)
            ? resolvedDefault
            : null;
        return new DocxStyleSet(runDefaults, paragraphDefaults, paragraphStyles, characterStyles, resolvedTableStyles, defaultTableStyleId, defaultTableStyle)
        {
            RunThemeColors = runThemeColors,
            NumberingStyles = numberingStyles,
            HasParagraphDefaultOwner = paragraphDefaultOwner is not null,
            DeclaredDefaultParagraphStyleId = defaultParagraphStyleIds.Count == 1 ? defaultParagraphStyleIds[0] : null,
            // Word supplies Normal when no paragraph default is declared.
            // This identity is separate from property inheritance.
            ContextualSpacingDefaultStyleId = defaultParagraphStyleIds.Count switch
            {
                0 => "Normal",
                1 => defaultParagraphStyleIds[0],
                _ => null
            }
        };
    }

    private static DocxStyleCatalog ToStyleCatalog(DocxStyleSet styles)
    {
        return new DocxStyleCatalog(
            styles.RunDefaults != DocxResolvedRunProperties.Empty,
            styles.ParagraphDefaults != DocxResolvedParagraphProperties.Empty,
            styles.DefaultTableStyleId,
            styles.ParagraphStyles
                .OrderBy(style => style.Key, StringComparer.Ordinal)
                .Select(style => ToStyleDefinitionSummary(style.Key, style.Value))
                .ToArray(),
            styles.CharacterStyles
                .OrderBy(style => style.Key, StringComparer.Ordinal)
                .Select(style => ToStyleDefinitionSummary(style.Key, style.Value))
                .ToArray(),
            styles.TableStyles
                .OrderBy(style => style.Key, StringComparer.Ordinal)
                .Select(style => ToTableStyleDefinitionSummary(style.Key, style.Value))
                .ToArray());
    }

    private static DocxStyleDefinitionSummary ToStyleDefinitionSummary(string styleId, DocxStyle style)
    {
        return new DocxStyleDefinitionSummary(
            styleId,
            style.BasedOnStyleId,
            style.Paragraph != DocxResolvedParagraphProperties.Empty,
            style.Run != DocxResolvedRunProperties.Empty);
    }

    private static DocxTableStyleDefinitionSummary ToTableStyleDefinitionSummary(string styleId, DocxTableStyle style)
    {
        return new DocxTableStyleDefinitionSummary(
            styleId,
            style.BasedOnStyleId,
            style.Table != DocxTableStyleProperties.Empty,
            style.Cell != DocxTableCellStyle.Empty,
            style.Cell.Paragraph != DocxResolvedParagraphProperties.Empty,
            style.Cell.Run != DocxResolvedRunProperties.Empty,
            style.TableBorders.Count,
            style.ConditionalRegions.Count);
    }

    private static DocxResolvedParagraphProperties ResolveParagraphProperties(
        DocxResolvedParagraphProperties directProperties,
        string? paragraphStyleId,
        DocxStyleSet styles,
        DocxResolvedParagraphProperties? tableStyleProperties)
    {
        DocxResolvedParagraphProperties result = styles.ParagraphDefaults;
        // Table formatting supplies defaults below the paragraph's named style,
        // just as it does for run properties. Direct properties remain last.
        if (tableStyleProperties is { } tableProperties)
        {
            result = result.Merge(tableProperties);
        }

        foreach (DocxStyle style in EnumerateStyleInheritance(paragraphStyleId, styles.ParagraphStyles))
        {
            result = result.Merge(style.Paragraph);
        }

        return result.Merge(directProperties);
    }

    private static DocxParagraphStyleResolution CreateParagraphStyleResolution(
        XElement? directProperties,
        string? paragraphStyleId,
        DocxStyleSet styles,
        DocxResolvedParagraphProperties? tableStyleProperties)
    {
        DocxStyle[] styleChain = EnumerateStyleInheritance(paragraphStyleId, styles.ParagraphStyles).ToArray();
        return new DocxParagraphStyleResolution(
            paragraphStyleId,
            paragraphStyleId is not null && styleChain.Length != 0,
            styleChain.Length,
            styles.ParagraphDefaults != DocxResolvedParagraphProperties.Empty,
            HasDirectParagraphProperties(directProperties),
            tableStyleProperties is not null && tableStyleProperties.Value != DocxResolvedParagraphProperties.Empty);
    }

    private static bool HasDirectParagraphProperties(XElement? properties)
    {
        return properties?.Elements().Any(element =>
            element.Name != WordprocessingNamespace + "pStyle" &&
            element.Name != WordprocessingNamespace + "rPr") == true;
    }

    private static DocxResolvedRunProperties ResolveRunProperties(
        XElement? directProperties,
        string? paragraphStyleId,
        string? characterStyleId,
        DocxStyleSet styles,
        DocxResolvedRunProperties? tableStyleProperties,
        out DocxRunStyleResolution resolution)
    {
        DocxResolvedRunProperties result = styles.RunDefaults;
        if (tableStyleProperties is { } tableProperties)
        {
            result = result.MergeStyleLevel(tableProperties, styles.RunDefaults);
        }

        // Unstyled runs inherit Normal without rewriting the authored paragraph
        // style. Derive provenance while resolving those same effective owners.
        DocxResolvedRunProperties? paragraphLevel = null;
        bool hasParagraphRunProperties = false;
        foreach (DocxStyle paragraphStyle in EnumerateStyleInheritance(paragraphStyleId ?? "Normal", styles.ParagraphStyles))
        {
            hasParagraphRunProperties |= paragraphStyle.Run != DocxResolvedRunProperties.Empty;
            paragraphLevel = paragraphLevel is { } inherited ? inherited.Merge(paragraphStyle.Run) : paragraphStyle.Run;
        }
        if (paragraphLevel is { } paragraphProperties) result = result.MergeStyleLevel(paragraphProperties, styles.RunDefaults);

        DocxResolvedRunProperties? characterLevel = null;
        int characterDepth = 0;
        bool hasCharacterRunProperties = false;
        foreach (DocxStyle characterStyle in EnumerateStyleInheritance(characterStyleId, styles.CharacterStyles))
        {
            characterDepth++;
            hasCharacterRunProperties |= characterStyle.Run != DocxResolvedRunProperties.Empty;
            characterLevel = characterLevel is { } inherited ? inherited.Merge(characterStyle.Run) : characterStyle.Run;
        }
        if (characterLevel is { } characterProperties) result = result.MergeStyleLevel(characterProperties, styles.RunDefaults);

        resolution = new DocxRunStyleResolution(
            characterStyleId,
            characterStyleId is not null && characterDepth != 0,
            characterDepth,
            styles.RunDefaults != DocxResolvedRunProperties.Empty,
            hasParagraphRunProperties,
            hasCharacterRunProperties,
            HasDirectRunProperties(directProperties),
            tableStyleProperties is not null && tableStyleProperties.Value != DocxResolvedRunProperties.Empty);
        // Word admits cs on the run itself. Font slots and script-specific
        // formatting can still come from the normal style cascade.
        return result.Merge(ReadRunProperties(directProperties, styles.RunThemeColors)) with
        {
            ForceComplexScript = ReadOnOff(directProperties?.Element(WordprocessingNamespace + "cs")) == true
        };
    }

    private static bool HasDirectRunProperties(XElement? properties)
    {
        return properties?.Elements().Any(element => element.Name != WordprocessingNamespace + "rStyle") == true;
    }

    private static IEnumerable<DocxStyle> EnumerateStyleInheritance(string? styleId, IReadOnlyDictionary<string, DocxStyle> styles)
    {
        if (styleId is null)
        {
            yield break;
        }

        var chain = new Stack<DocxStyle>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        string? currentStyleId = styleId;
        while (currentStyleId is not null && seen.Add(currentStyleId) && styles.TryGetValue(currentStyleId, out DocxStyle? style))
        {
            chain.Push(style);
            currentStyleId = style.BasedOnStyleId;
        }

        while (chain.Count != 0)
        {
            yield return chain.Pop();
        }
    }

    private static DocxResolvedParagraphProperties ReadParagraphProperties(XElement? properties,
        IReadOnlyDictionary<string, string>? themeColors, bool includeNumberingLevel = true)
    {
        string? alignmentValue = ReadAlignmentValue(properties);
        DocxTextAlignment? alignment = ReadAlignment(alignmentValue);
        XElement? spacing = properties?.Element(WordprocessingNamespace + "spacing");
        double? before = ReadTwipsAttribute(spacing, WordprocessingNamespace + "before");
        double? after = ReadTwipsAttribute(spacing, WordprocessingNamespace + "after");
        string? lineRule = (string?)spacing?.Attribute(WordprocessingNamespace + "lineRule");
        (long Value, bool IsPhysical)? lineSpacing = null;
        if (spacing?.Attribute(WordprocessingNamespace + "line") is { } line)
        {
            // Validate every source declaration, including unused styles, under
            // its own rule. Retain the unit for paragraph publication after inheritance.
            if (!UsesPointLineSpacing(lineRule))
                lineSpacing = (int.Parse(line.Value, CultureInfo.InvariantCulture), false);
            else if (OoxUnits.ReadUniversalTwipsMeasure(line.Value, allowNegativeMeasure: true) is { } physical)
                lineSpacing = (physical, true);
            else
                lineSpacing = (long.Parse(line.Value, CultureInfo.InvariantCulture), false);
        }

        DocxParagraphSpacing paragraphSpacing = new(
            (string?)spacing?.Attribute(WordprocessingNamespace + "before"),
            (string?)spacing?.Attribute(WordprocessingNamespace + "after"),
            (string?)spacing?.Attribute(WordprocessingNamespace + "beforeLines"),
            (string?)spacing?.Attribute(WordprocessingNamespace + "afterLines"),
            (string?)spacing?.Attribute(WordprocessingNamespace + "beforeAutospacing"),
            (string?)spacing?.Attribute(WordprocessingNamespace + "afterAutospacing"),
            (string?)spacing?.Attribute(WordprocessingNamespace + "line"),
            lineRule,
            ReadOnOff(properties?.Element(WordprocessingNamespace + "contextualSpacing")));
        DocxParagraphKeepRules keepRules = new(
            ReadOnOff(properties?.Element(WordprocessingNamespace + "keepNext")),
            ReadOnOff(properties?.Element(WordprocessingNamespace + "keepLines")),
            ReadOnOff(properties?.Element(WordprocessingNamespace + "widowControl")));
        DocxParagraphIndent indent = ReadParagraphIndent(properties);
        int? startCharacters = ReadStartCharacterIndent(properties);
        IReadOnlyList<DocxTabStop> tabStops = ReadParagraphTabStops(properties);
        XElement? snapToGrid = properties?.Element(WordprocessingNamespace + "snapToGrid");
        XElement? pageBreakBefore = properties?.Element(WordprocessingNamespace + "pageBreakBefore");
        XElement? wordWrap = properties?.Element(WordprocessingNamespace + "wordWrap");
        XElement? shading = properties?.Element(WordprocessingNamespace + "shd");
        XElement? numbering = properties?.Element(WordprocessingNamespace + "numPr");

        return new DocxResolvedParagraphProperties(
            alignment,
            alignmentValue,
            before,
            after,
            lineSpacing,
            paragraphSpacing,
            keepRules,
            indent,
            tabStops,
            ReadOnOff(snapToGrid),
            (string?)snapToGrid?.Attribute(WordprocessingNamespace + "val"),
            ReadOnOff(pageBreakBefore),
            (string?)pageBreakBefore?.Attribute(WordprocessingNamespace + "val"),
            ReadOnOff(wordWrap),
            (string?)wordWrap?.Attribute(WordprocessingNamespace + "val"))
        {
            RightToLeft = ReadOnOff(properties?.Element(WordprocessingNamespace + "bidi")),
            StartCharacterUnits = startCharacters,
            IndependentTwipsStart = startCharacters is null or 0 ? (indent.LeftPoints, indent.LeftValue) : default,
            BorderDeclarations = properties?.Element(WordprocessingNamespace + "pBdr") is null ? 0 : 1,
            NumberingId = OoxXml.NormalizeDecimalId((string?)numbering?.Element(WordprocessingNamespace + "numId")?.Attribute(WordprocessingNamespace + "val")),
            // Paragraph styles select their associated abstract level through
            // pStyle. A style's own ilvl is not a direct paragraph override.
            NumberingLevel = includeNumberingLevel && numbering?.Element(WordprocessingNamespace + "ilvl")?
                .Attribute(WordprocessingNamespace + "val") is { } numberingLevel
                    ? int.Parse(numberingLevel.Value, CultureInfo.InvariantCulture) : null,
            // Word retains inherited paragraph shading for a nil declaration
            // (independent ParagraphShading flow/cell controls). Other declarations
            // replace the complete shading value rather than mixing its attributes.
            Shading = shading is null || string.Equals((string?)shading.Attribute(WordprocessingNamespace + "val"), "nil", StringComparison.OrdinalIgnoreCase)
                ? null : new(ReadShadingFill(shading, themeColors),
                    (string?)shading.Attribute(WordprocessingNamespace + "val"),
                    (string?)shading.Attribute(WordprocessingNamespace + "color"))
        };
    }

    private static bool UsesPointLineSpacing(string? rule) =>
        string.Equals(rule, "exact", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(rule, "atLeast", StringComparison.OrdinalIgnoreCase);

    private static (double? Factor, double? Points) ResolveLineSpacing(DocxResolvedParagraphProperties paragraph)
    {
        if (paragraph.LineSpacing is not { } line) return default;
        if (UsesPointLineSpacing(paragraph.Spacing.LineRuleValue))
            return (null, OoxUnits.TwipsToPoints(line.Value));
        if (line.IsPhysical)
            throw new FormatException("Physical DOCX line spacing requires an exact or atLeast line rule.");
        return (checked((int)line.Value) / 240d, null);
    }

    private static IReadOnlyList<DocxTabStop> ReadParagraphTabStops(XElement? properties)
    {
        return properties?
            .Element(WordprocessingNamespace + "tabs")
            ?.Elements(WordprocessingNamespace + "tab")
            .Select(tab => new DocxTabStop(
                ReadTwipsAttribute(tab, WordprocessingNamespace + "pos", allowNegativeMeasure: true),
                (string?)tab.Attribute(WordprocessingNamespace + "pos"),
                (string?)tab.Attribute(WordprocessingNamespace + "val"),
                (string?)tab.Attribute(WordprocessingNamespace + "leader")))
            .ToArray() ?? [];
    }

    private static DocxParagraphIndent ReadParagraphIndent(XElement? properties)
    {
        XElement? indent = properties?.Element(WordprocessingNamespace + "ind");
        XName hanging = WordprocessingNamespace + "hanging";
        // On one indentation element, an explicit hanging value owns the first line.
        bool hasHanging = indent?.Attribute(hanging) is not null;
        XName firstLine = WordprocessingNamespace + "firstLine";
        return new DocxParagraphIndent(
            ReadLogicalStartTwips(indent),
            ReadLogicalEndTwips(indent),
            hasHanging ? null : ReadTwipsAttribute(indent, firstLine),
            ReadTwipsAttribute(indent, hanging),
            ReadLogicalStartValue(indent),
            ReadLogicalEndValue(indent),
            hasHanging ? null : (string?)indent?.Attribute(firstLine),
            (string?)indent?.Attribute(hanging));
    }

    private static int? ReadStartCharacterIndent(XElement? properties)
    {
        XNamespace w = WordprocessingNamespace;
        XElement? indent = properties?.Element(w + "ind");
        XAttribute? characters = indent?.Attribute(w + "startChars") ?? indent?.Attribute(w + "leftChars");
        return int.TryParse((string?)characters, NumberStyles.Integer, CultureInfo.InvariantCulture, out int units)
            ? units : null;
    }

    private static double NormalCharacterFontSize(DocxStyleSet styles) =>
        ResolveRunProperties(null, "Normal", null, styles, null, out _).SelectedFontSize
            ?? DocxDefaults.UnstyledRunFontSizePoints;

    private static DocxParagraphIndent ResolveInheritedCharacterStartIndent(DocxResolvedParagraphProperties direct,
        DocxResolvedParagraphProperties resolved, DocxStyleSet styles)
    {
        DocxParagraphIndent indent = resolved.Indent;
        // Direct nonzero character-unit indents retain their existing handling.
        if (direct.StartCharacterUnits is not (null or 0))
            return indent;

        if (resolved.StartCharacterUnits is int units && units > 0)
            return indent with { CharacterLeftPoints = units * NormalCharacterFontSize(styles) / 100d };

        // A zero character indent clears older character formatting. A twips
        // companion from an older character declaration is not a physical inset.
        return resolved.StartCharacterUnits is 0
            ? indent with { LeftPoints = resolved.IndependentTwipsStart.Points, LeftValue = resolved.IndependentTwipsStart.Value }
            : indent;
    }

    private static DocxParagraphIndent ResolveFirstLineCharacterIndent(XElement? properties, DocxParagraphIndent indent,
        IReadOnlyList<DocxTextRun> runs, DocxBodyCharacterMetrics metrics, bool? snapToGrid)
    {
        XNamespace w = WordprocessingNamespace;
        XElement? source = properties?.Element(w + "ind");
        if (ReadNonNegativeIntAttribute(source, w + "firstLineChars") is not int units || units == 0 ||
            indent.HangingPoints is not null || ReadNonNegativeIntAttribute(source, w + "hangingChars") is > 0 ||
            (metrics.GridPitchPoints is not null && snapToGrid == false))
        {
            return indent;
        }

        double? pitch = metrics.GridPitchPoints ??
            runs.FirstOrDefault(run => !run.EffectiveProperties.Hidden && !string.IsNullOrWhiteSpace(run.Text))
                ?.EffectiveProperties.FontSize;
        return pitch is > 0d ? indent with { FirstLinePoints = units * pitch.Value / 100d } : indent;
    }

    private static DocxParagraphIndent ResolveLegacyCharacterHangingIndent(XElement? properties,
        DocxParagraphIndent indent, DocxStyleSet styles)
    {
        const string twipsFallback = "31680";
        if (OoxXml.TrimXmlToken(indent.LeftValue) != twipsFallback ||
            OoxXml.TrimXmlToken(indent.FirstLineValue) != twipsFallback)
        {
            return indent;
        }

        XNamespace w = WordprocessingNamespace;
        XElement? source = properties?.Element(w + "ind");
        if (source is null || ReadNonNegativeIntAttribute(source, w + "hangingChars") is not int hanging || hanging == 0)
            return indent;
        int? start = ReadNonNegativeIntAttribute(source, w + "startChars") ??
            ReadNonNegativeIntAttribute(source, w + "leftChars");
        double pointsPerUnit = NormalCharacterFontSize(styles) / 100d;
        double hangingPoints = hanging * pointsPerUnit;

        // Word uses the character inset as the first-line origin with this paired twips fallback.
        // Store the continuation origin and hanging distance for the shared paragraph layout.
        return indent with
        {
            LeftPoints = (start ?? 0) * pointsPerUnit + hangingPoints,
            FirstLinePoints = null,
            FirstLineValue = null,
            HangingPoints = hangingPoints,
            HangingValue = (string?)source.Attribute(w + "hangingChars")
        };
    }

    private static string? ReadAlignmentValue(XElement? properties)
    {
        return (string?)properties
            ?.Element(WordprocessingNamespace + "jc")
            ?.Attribute(WordprocessingNamespace + "val");
    }

    private static DocxTextAlignment? ReadAlignment(string? value)
    {
        return value switch
        {
            "center" => DocxTextAlignment.Center,
            // Paragraph layout uses left-to-right frames.
            "left" or "start" => DocxTextAlignment.Left,
            "right" or "end" => DocxTextAlignment.Right,
            "both" => DocxTextAlignment.Justified,
            null => null,
            _ => DocxTextAlignment.Left
        };
    }

    private static DocxResolvedRunProperties ReadRunProperties(XElement? properties, IReadOnlyDictionary<string, string>? runThemeColors)
    {
        double? fontSize = ReadRunSize(properties?.Element(WordprocessingNamespace + "sz"));
        string? color = ReadRunColor(properties?.Element(WordprocessingNamespace + "color"), runThemeColors);
        string? fontFamily = (string?)properties?
            .Element(WordprocessingNamespace + "rFonts")
            ?.Attribute(WordprocessingNamespace + "ascii");
        bool? bold = ReadOnOff(properties?.Element(WordprocessingNamespace + "b"));
        bool? italic = ReadOnOff(properties?.Element(WordprocessingNamespace + "i"));
        bool? complexScriptBold = ReadOnOff(properties?.Element(WordprocessingNamespace + "bCs"));
        bool? complexScriptItalic = ReadOnOff(properties?.Element(WordprocessingNamespace + "iCs"));
        bool? allCaps = ReadOnOff(properties?.Element(WordprocessingNamespace + "caps"));
        XElement? smallCapsElement = properties?.Element(WordprocessingNamespace + "smallCaps");
        bool? smallCaps = ReadOnOff(smallCapsElement);
        string? smallCapsValue = (string?)smallCapsElement?.Attribute(WordprocessingNamespace + "val");
        XElement? hiddenElement = properties?.Element(WordprocessingNamespace + "vanish");
        bool? hidden = ReadOnOff(hiddenElement);
        string? hiddenValue = (string?)hiddenElement?.Attribute(WordprocessingNamespace + "val");
        XElement? strikeElement = properties?.Element(WordprocessingNamespace + "strike");
        XElement? doubleStrikeElement = properties?.Element(WordprocessingNamespace + "dstrike");
        bool? strike = ReadOnOff(strikeElement);
        bool? doubleStrike = ReadOnOff(doubleStrikeElement);
        string? strikeValue = (string?)strikeElement?.Attribute(WordprocessingNamespace + "val");
        string? doubleStrikeValue = (string?)doubleStrikeElement?.Attribute(WordprocessingNamespace + "val");
        double? characterSpacingPoints = ReadSignedTwipsElement(properties?.Element(WordprocessingNamespace + "spacing"));
        string? verticalAlignmentValue = (string?)properties?
            .Element(WordprocessingNamespace + "vertAlign")
            ?.Attribute(WordprocessingNamespace + "val");
        string? highlightValue = (string?)properties?
            .Element(WordprocessingNamespace + "highlight")
            ?.Attribute(WordprocessingNamespace + "val");
        XElement? shading = properties?.Element(WordprocessingNamespace + "shd");
        string? shadingValue = (string?)shading?.Attribute(WordprocessingNamespace + "val");
        string? shadingFill = string.Equals(shadingValue, "clear", StringComparison.OrdinalIgnoreCase)
            ? ReadShadingFill(shading, runThemeColors)
            : (string?)shading?.Attribute(WordprocessingNamespace + "fill");
        string? shadingColor = (string?)shading?.Attribute(WordprocessingNamespace + "color");
        XElement? underlineElement = properties?.Element(WordprocessingNamespace + "u");
        string? underlineValue = (string?)underlineElement?.Attribute(WordprocessingNamespace + "val");
        string? underlineColor = (string?)underlineElement?.Attribute(WordprocessingNamespace + "color");
        bool? underline = underlineElement is not null
            ? !string.Equals(underlineValue, "none", StringComparison.OrdinalIgnoreCase)
            : null;
        return new DocxResolvedRunProperties(fontSize, color, fontFamily, bold, italic, complexScriptBold, complexScriptItalic, underline, underlineValue, ReadRunFonts(properties), characterSpacingPoints, allCaps, verticalAlignmentValue, strike, strikeValue, doubleStrike, doubleStrikeValue, highlightValue, shadingFill, shadingValue, shadingColor, smallCaps, smallCapsValue, hidden, hiddenValue, underlineColor)
        {
            ComplexScriptFontSize = ReadRunSize(properties?.Element(WordprocessingNamespace + "szCs"), complexScript: true),
            SnapToGrid = ReadOnOff(properties?.Element(WordprocessingNamespace + "snapToGrid")),
            BaselinePositionPoints = ReadRunBaselinePosition(properties?.Element(WordprocessingNamespace + "position")),
            CharacterWidthScale = ReadRunCharacterWidthScale(properties?.Element(WordprocessingNamespace + "w")),
            KerningMinimumHalfPointsValue = properties?.Element(WordprocessingNamespace + "kern") is { } kern
                ? (string?)kern.Attribute(WordprocessingNamespace + "val") ?? string.Empty : null
        };
    }

    private static double? ReadRunBaselinePosition(XElement? position) =>
        int.TryParse(OoxXml.TrimXmlToken((string?)position?.Attribute(WordprocessingNamespace + "val")), NumberStyles.AllowLeadingSign,
            CultureInfo.InvariantCulture, out int halfPoints) ? halfPoints / 2d : null;

    private static double? ReadRunCharacterWidthScale(XElement? element)
    {
        if (element is null) return null;
        if (element.Attribute(WordprocessingNamespace + "val") is not { } value) return 1d;
        ReadOnlySpan<char> token = OoxXml.TrimXmlToken(value.Value).AsSpan();
        NumberStyles syntax = NumberStyles.AllowLeadingSign;
        if (!token.IsEmpty && token[^1] == '%')
        {
            token = token[..^1];
            syntax |= NumberStyles.AllowDecimalPoint;
        }
        // Word's ST_TextScale uses percentages from 1 to 600.
        return decimal.TryParse(token, syntax, CultureInfo.InvariantCulture, out decimal percent) &&
            percent is >= 1m and <= 600m ? (double)(percent / 100m) : null;
    }

    private static double? ReadRunSize(XElement? element, bool complexScript = false)
    {
        if (element?.Attribute(WordprocessingNamespace + "val") is not { } value) return null;
        if (OoxUnits.ReadUniversalMeasurePoints(value.Value) is decimal points && points <= int.MaxValue / 2m)
            return !complexScript || points > 0m ? (double)points : null;

        if (!complexScript) return int.Parse(value.Value, CultureInfo.InvariantCulture) / 2d;
        return int.TryParse(value.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int halfPoints) && halfPoints > 0
            ? halfPoints / 2d : null;
    }

    private static DocxRunFonts ReadRunFonts(XElement? properties)
    {
        XElement? fonts = properties?.Element(WordprocessingNamespace + "rFonts");
        return fonts is null
            ? DocxRunFonts.Empty
            : new DocxRunFonts(
                (string?)fonts.Attribute(WordprocessingNamespace + "ascii"),
                (string?)fonts.Attribute(WordprocessingNamespace + "hAnsi"),
                (string?)fonts.Attribute(WordprocessingNamespace + "eastAsia"),
                (string?)fonts.Attribute(WordprocessingNamespace + "cs"),
                (string?)fonts.Attribute(WordprocessingNamespace + "asciiTheme"),
                (string?)fonts.Attribute(WordprocessingNamespace + "hAnsiTheme"),
                (string?)fonts.Attribute(WordprocessingNamespace + "eastAsiaTheme"),
                (string?)fonts.Attribute(WordprocessingNamespace + "cstheme") ??
                (string?)fonts.Attribute(WordprocessingNamespace + "csTheme"));
    }

    private static bool? ReadOnOff(XElement? element)
    {
        if (element is null)
        {
            return null;
        }

        return OoxBoolean.ParseElement(element, false, valueAttributeName: WordprocessingNamespace + "val");
    }

    private static double? ReadTwipsAttribute(XElement? element, XName name,
        bool allowNegativeMeasure = false, string? malformedMessage = null)
    {
        if (element?.Attribute(name) is not { } value)
        {
            return null;
        }

        try
        {
            long? physical = OoxUnits.ReadUniversalTwipsMeasure(value.Value, allowNegativeMeasure);
            return OoxUnits.TwipsToPoints(physical ?? long.Parse(value.Value, CultureInfo.InvariantCulture));
        }
        catch (Exception ex) when (ex is FormatException or OverflowException)
        {
            throw new InvalidDataException(malformedMessage ?? "Malformed DOCX twips attribute [" + name.LocalName + "].", ex);
        }
    }

    private static double? ReadSignedTwipsElement(XElement? element) =>
        ReadSignedTwipsMeasure((string?)element?.Attribute(WordprocessingNamespace + "val"));

    private static double? ReadSignedTwipsMeasure(string? value)
    {
        if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips))
            return OoxUnits.TwipsToPoints(twips);

        const decimal twipsPerPoint = (decimal)OoxUnits.TwipsPerPoint;
        return OoxUnits.ReadUniversalMeasurePoints(value.AsSpan(), allowNegativeMeasure: true) is decimal points &&
            points >= int.MinValue / twipsPerPoint && points <= int.MaxValue / twipsPerPoint
            ? (double)points : null;
    }

    private static double? ReadLogicalStartTwips(XElement? indent)
    {
        return ReadTwipsAttribute(indent, WordprocessingNamespace + "start", allowNegativeMeasure: true) ??
            ReadTwipsAttribute(indent, WordprocessingNamespace + "left", allowNegativeMeasure: true);
    }

    private static double? ReadLogicalEndTwips(XElement? indent)
    {
        return ReadTwipsAttribute(indent, WordprocessingNamespace + "end", allowNegativeMeasure: true) ??
            ReadTwipsAttribute(indent, WordprocessingNamespace + "right", allowNegativeMeasure: true);
    }

    private static string? ReadLogicalStartValue(XElement? indent)
    {
        return (string?)indent?.Attribute(WordprocessingNamespace + "start") ??
            (string?)indent?.Attribute(WordprocessingNamespace + "left");
    }

    private static string? ReadLogicalEndValue(XElement? indent)
    {
        return (string?)indent?.Attribute(WordprocessingNamespace + "end") ??
            (string?)indent?.Attribute(WordprocessingNamespace + "right");
    }

    private static bool HasCharacterUnitIndent(XElement indent)
    {
        return indent.Attribute(WordprocessingNamespace + "leftChars") is not null ||
            indent.Attribute(WordprocessingNamespace + "rightChars") is not null ||
            indent.Attribute(WordprocessingNamespace + "startChars") is not null ||
            indent.Attribute(WordprocessingNamespace + "endChars") is not null ||
            indent.Attribute(WordprocessingNamespace + "firstLineChars") is not null ||
            indent.Attribute(WordprocessingNamespace + "hangingChars") is not null;
    }

    private static bool HasUnsupportedNumberingIndent(XElement level)
    {
        XElement? indent = level
            .Element(WordprocessingNamespace + "pPr")
            ?.Element(WordprocessingNamespace + "ind");
        return indent is not null && HasCharacterUnitIndent(indent);
    }

    private static bool HasUnsupportedParagraphSpacingVariant(XElement spacing)
    {
        string? lineRule = (string?)spacing.Attribute(WordprocessingNamespace + "lineRule");
        return lineRule is not null &&
            !lineRule.Equals("auto", StringComparison.OrdinalIgnoreCase) &&
            !lineRule.Equals("exact", StringComparison.OrdinalIgnoreCase) &&
            !lineRule.Equals("atLeast", StringComparison.OrdinalIgnoreCase);
    }

    private static int? ReadNonNegativeIntAttribute(XElement? element, XName name)
    {
        if (element?.Attribute(name) is not { } value ||
            !int.TryParse(value.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) ||
            parsed < 0)
        {
            return null;
        }

        return parsed;
    }

    private sealed record DocxStyleSet(
        DocxResolvedRunProperties RunDefaults,
        DocxResolvedParagraphProperties ParagraphDefaults,
        IReadOnlyDictionary<string, DocxStyle> ParagraphStyles,
        IReadOnlyDictionary<string, DocxStyle> CharacterStyles,
        IReadOnlyDictionary<string, DocxTableStyle> TableStyles,
        string? DefaultTableStyleId,
        DocxTableStyle? DefaultTableStyle)
    {
        public IReadOnlyDictionary<string, string>? RunThemeColors { get; init; }
        public bool HasParagraphDefaultOwner { get; init; }
        public IReadOnlyDictionary<string, string?>? NumberingStyles { get; init; }
        public string? DeclaredDefaultParagraphStyleId { get; init; }
        public string? ContextualSpacingDefaultStyleId { get; init; }
        public static DocxStyleSet Empty { get; } = new(
            new DocxResolvedRunProperties(null, null, null, null, null, null, null, null, null, DocxRunFonts.Empty, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null),
            new DocxResolvedParagraphProperties(null, null, null, null, null, DocxParagraphSpacing.Empty, DocxParagraphKeepRules.Empty, DocxParagraphIndent.Empty, [], null, null, null, null, null, null),
            new Dictionary<string, DocxStyle>(),
            new Dictionary<string, DocxStyle>(),
            new Dictionary<string, DocxTableStyle>(),
            null,
            null);
    }

    private sealed record DocxStyle(string? BasedOnStyleId, DocxResolvedParagraphProperties Paragraph, DocxResolvedRunProperties Run);

    private sealed record ParagraphBreakPart(
        XElement? Paragraph,
        string? BreakValue,
        bool StartsAfterBreak,
        bool EndsBeforeBreak,
        bool IsFirstFragment = false);

    private static DocxTextRunStyle ReadTextRunStyle(XElement? properties, IReadOnlyDictionary<string, string>? runThemeColors)
    {
        DocxResolvedRunProperties run = ReadRunProperties(properties, runThemeColors);
        return new DocxTextRunStyle(
            run.FontSize,
            run.ColorHex,
            run.Bold,
            run.Italic,
            run.Underline,
            run.UnderlineValue,
            run.FontFamily,
            run.Fonts,
            run.CharacterSpacingPoints,
            run.AllCaps,
            run.VerticalAlignmentValue,
            run.Strike,
            run.StrikeValue,
            run.DoubleStrike,
            run.DoubleStrikeValue,
            run.HighlightValue,
            run.ShadingFillHex,
            run.ShadingValue,
            run.ShadingColor,
            run.SmallCaps,
            run.SmallCapsValue,
            run.Hidden,
            run.HiddenValue,
            run.UnderlineColorHex)
        {
            KerningMinimumHalfPointsValue = run.KerningMinimumHalfPointsValue,
            CharacterWidthScale = run.CharacterWidthScale
        };
    }

    private readonly record struct DocxResolvedParagraphProperties(
        DocxTextAlignment? Alignment,
        string? AlignmentValue,
        double? SpacingBeforePoints,
        double? SpacingAfterPoints,
        (long Value, bool IsPhysical)? LineSpacing,
        DocxParagraphSpacing Spacing,
        DocxParagraphKeepRules KeepRules,
        DocxParagraphIndent Indent,
        IReadOnlyList<DocxTabStop> TabStops,
        bool? SnapToGrid,
        string? SnapToGridValue,
        bool? PageBreakBefore,
        string? PageBreakBeforeValue,
        bool? WordWrap,
        string? WordWrapValue)
    {
        public bool? RightToLeft { get; init; }
        public int? StartCharacterUnits { get; init; }
        public (double? Points, string? Value) IndependentTwipsStart { get; init; }
        public string? NumberingId { get; init; }
        public int? NumberingLevel { get; init; }
        public DocxParagraphShading? Shading { get; init; }
        public int BorderDeclarations { get; init; }
        public static DocxResolvedParagraphProperties Empty { get; } = new(null, null, null, null, null, DocxParagraphSpacing.Empty, DocxParagraphKeepRules.Empty, DocxParagraphIndent.Empty, [], null, null, null, null, null, null);

        public DocxResolvedParagraphProperties Merge(DocxResolvedParagraphProperties other)
        {
            var spacing = Spacing.Merge(other.Spacing, out bool replaceBefore, out bool replaceAfter);
            return new DocxResolvedParagraphProperties(
                other.Alignment ?? Alignment,
                other.AlignmentValue ?? AlignmentValue,
                replaceBefore ? other.SpacingBeforePoints : SpacingBeforePoints,
                replaceAfter ? other.SpacingAfterPoints : SpacingAfterPoints,
                other.LineSpacing ?? LineSpacing,
                spacing,
                KeepRules.Merge(other.KeepRules),
                Indent.Merge(other.Indent),
                MergeTabStops(TabStops, other.TabStops),
                other.SnapToGrid ?? SnapToGrid,
                other.SnapToGridValue ?? SnapToGridValue,
                other.PageBreakBefore ?? PageBreakBefore,
                other.PageBreakBeforeValue ?? PageBreakBeforeValue,
                other.WordWrap ?? WordWrap,
                other.WordWrapValue ?? WordWrapValue)
            {
                Shading = other.Shading ?? Shading,
                BorderDeclarations = BorderDeclarations + other.BorderDeclarations,
                RightToLeft = other.RightToLeft ?? RightToLeft,
                StartCharacterUnits = other.StartCharacterUnits ?? StartCharacterUnits,
                IndependentTwipsStart = other.IndependentTwipsStart.Points is not null
                    ? other.IndependentTwipsStart : IndependentTwipsStart,
                NumberingId = other.NumberingId ?? NumberingId,
                NumberingLevel = other.NumberingLevel ?? NumberingLevel
            };
        }

        private static IReadOnlyList<DocxTabStop> MergeTabStops(
            IReadOnlyList<DocxTabStop> inherited, IReadOnlyList<DocxTabStop> current)
        {
            if (current.Count == 0) return inherited;
            if (inherited.Count == 0) return current;
            // Tabs are additive across the property cascade. A higher stop,
            // including clear, replaces only the inherited stop at its position.
            // Keep the authored records (and clear markers) for inspection.
            var positions = current.Where(stop => stop.PositionPoints is not null)
                .Select(stop => stop.PositionPoints!.Value).ToHashSet();
            return inherited.Where(stop => stop.PositionPoints is not { } position || !positions.Contains(position))
                .Concat(current).ToArray();
        }
    }
}
