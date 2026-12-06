using System.Globalization;
using System.Text;
using System.Xml.Linq;

using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    private static PptxTextOrientation ParseTextOrientation(string? orientation)
    {
        if (string.IsNullOrEmpty(orientation)) return PptxTextOrientation.Horizontal;
        ReadOnlySpan<char> token = orientation.AsSpan().Trim(" \t\r\n".AsSpan());
        if (token.Equals("horz", StringComparison.OrdinalIgnoreCase)) return PptxTextOrientation.Horizontal;
        if (token.Equals("vert", StringComparison.OrdinalIgnoreCase)) return PptxTextOrientation.Vertical;
        if (token.Equals("vert270", StringComparison.OrdinalIgnoreCase)) return PptxTextOrientation.Vertical270;
        if (token.Equals("eaVert", StringComparison.OrdinalIgnoreCase)) return PptxTextOrientation.EastAsianVertical;
        if (token.Equals("mongolianVert", StringComparison.OrdinalIgnoreCase)) return PptxTextOrientation.MongolianVertical;
        if (token.Equals("wordArtVert", StringComparison.OrdinalIgnoreCase)) return PptxTextOrientation.WordArtVertical;
        if (token.Equals("wordArtVertRtl", StringComparison.OrdinalIgnoreCase)) return PptxTextOrientation.WordArtVerticalRightToLeft;
        return PptxTextOrientation.Unknown;
    }

    private static double TextOrientationRotationDegrees(PptxTextOrientation orientation)
    {
        return orientation switch
        {
            PptxTextOrientation.Vertical270 => 270d,
            PptxTextOrientation.Vertical or
            PptxTextOrientation.EastAsianVertical or
            PptxTextOrientation.MongolianVertical or
            PptxTextOrientation.WordArtVertical or
            PptxTextOrientation.WordArtVerticalRightToLeft => 90d,
            _ => 0d
        };
    }

    private static double ShapeWritingModeClipRotation(ShapeBounds bounds, PptxTextOrientation orientation) =>
        bounds.RotationDegrees % 90d == 0d ? TextOrientationRotationDegrees(orientation) : 0d;

    private static double DefaultShapeTextRotationDegrees(ShapeBounds bounds, bool useVerticalFlipOnly = false) =>
        (useVerticalFlipOnly ? bounds.FlipVertical : bounds.FlipHorizontal != bounds.FlipVertical)
            ? NormalizeRotationDegrees(bounds.RotationDegrees + 180d)
            : bounds.RotationDegrees;

    private static double? ParseTextBodyRotationDegrees(string? rotation)
    {
        return rotation is not null &&
            long.TryParse(rotation, NumberStyles.Integer, CultureInfo.InvariantCulture, out long rotationValue)
                ? rotationValue / 60000d
                : null;
    }

    private static double NormalizeRotationDegrees(double rotationDegrees)
    {
        double normalized = rotationDegrees % 360d;
        return normalized < 0d ? normalized + 360d : normalized;
    }

    private static (double Scale, PptxTextBodyPropertySource Source, string? Value) ReadNormAutofitFontScale(
        XElement? autofit,
        PptxTextBodyPropertySource autofitSource)
    {
        if (autofit?.Name.LocalName != "normAutofit" ||
            autofit.Attribute("fontScale") is not { } fontScale)
        {
            return (1d, PptxTextBodyPropertySource.DefaultValue, null);
        }

        if (!OoxXml.TryParsePercentage(fontScale.Value, out double fontScaleValue))
        {
            return (1d, autofitSource, fontScale.Value);
        }

        double scale = Math.Clamp(
            fontScaleValue,
            PptxTextMetricRules.MinimumAutofitScale,
            PptxTextMetricRules.MaximumAutofitScale);
        return (scale, autofitSource, fontScale.Value);
    }

    private static (double Scale, PptxTextBodyPropertySource Source, string? Value) ReadNormAutofitLineSpacingScale(
        XElement? autofit,
        PptxTextBodyPropertySource autofitSource)
    {
        if (autofit?.Name.LocalName != "normAutofit" ||
            autofit.Attribute("lnSpcReduction") is not { } reduction)
        {
            return (1d, PptxTextBodyPropertySource.DefaultValue, null);
        }

        if (!OoxXml.TryParsePercentage(reduction.Value, out double reductionValue))
        {
            return (1d, autofitSource, reduction.Value);
        }

        double reductionRatio = Math.Clamp(reductionValue, 0d, PptxTextMetricRules.MaximumLineSpacingReduction);
        return (1d - reductionRatio, autofitSource, reduction.Value);
    }

    private static PptxTextWrapMode ParseTextWrapMode(string? wrap)
    {
        if (string.IsNullOrEmpty(wrap)) return PptxTextWrapMode.Square;
        string? token = OoxXml.TrimXmlToken(wrap);
        if (string.Equals(token, "none", StringComparison.OrdinalIgnoreCase)) return PptxTextWrapMode.None;
        if (string.Equals(token, "square", StringComparison.OrdinalIgnoreCase)) return PptxTextWrapMode.Square;
        return PptxTextWrapMode.Unknown;
    }

    internal static PptxTextVerticalOverflow ParseTextVerticalOverflow(string? overflow)
    {
        if (string.IsNullOrEmpty(overflow)) return PptxTextVerticalOverflow.Overflow;
        // DrawingML uses an XML token for the vertical overflow attribute.
        ReadOnlySpan<char> token = overflow.AsSpan().Trim(" \t\r\n".AsSpan());
        if (token.Equals("clip", StringComparison.OrdinalIgnoreCase)) return PptxTextVerticalOverflow.Clip;
        if (token.Equals("ellipsis", StringComparison.OrdinalIgnoreCase)) return PptxTextVerticalOverflow.Ellipsis;
        if (token.Equals("overflow", StringComparison.OrdinalIgnoreCase)) return PptxTextVerticalOverflow.Overflow;
        return PptxTextVerticalOverflow.Unknown;
    }

    private static PptxTextAutofitMode ParseTextAutofitMode(string autofitMode)
    {
        // The reader only produces element-driven spellings, so anything else
        // falls back to Absent rather than inventing a mode.
        return autofitMode switch
        {
            "" => PptxTextAutofitMode.Absent,
            "noAutofit" => PptxTextAutofitMode.None,
            "spAutoFit" => PptxTextAutofitMode.Shape,
            "normAutofit" => PptxTextAutofitMode.Normal,
            _ when autofitMode.Equals("noAutofit", StringComparison.OrdinalIgnoreCase) => PptxTextAutofitMode.None,
            _ when autofitMode.Equals("spAutoFit", StringComparison.OrdinalIgnoreCase) => PptxTextAutofitMode.Shape,
            _ when autofitMode.Equals("normAutofit", StringComparison.OrdinalIgnoreCase) => PptxTextAutofitMode.Normal,
            _ => PptxTextAutofitMode.Absent
        };
    }

    private static (double Value, PptxTextBodyPropertySource Source, string? RawValue) ReadInset(
        XElement? bodyProperties,
        XElement? inheritedBodyProperties,
        string attributeName,
        long defaultEmu)
    {
        (string? value, PptxTextBodyPropertySource source) =
            ReadTextBodyAttributeWithSource(bodyProperties, inheritedBodyProperties, attributeName);

        long inset = OoxUnits.ReadCoordinateEmus(value) ?? defaultEmu;
        return (OoxUnits.EmuToPoints(inset), source, value);
    }

    private static double ReadParagraphSpacing(
        XElement? paragraphProperties,
        XElement? defaultParagraphProperties,
        string elementName,
        double referenceFontSize)
    {
        XElement? spacing = paragraphProperties?.Element(DrawingNamespace + elementName) ??
            defaultParagraphProperties?.Element(DrawingNamespace + elementName);
        if (spacing?.Element(DrawingNamespace + "spcPts")?.Attribute("val") is { } points)
        {
            return int.Parse(points.Value, CultureInfo.InvariantCulture) / 100d;
        }

        if (spacing?.Element(DrawingNamespace + "spcPct")?.Attribute("val") is { } percent)
        {
            return referenceFontSize * PptxTextMetricRules.ClampNonNegative(OoxXml.ParsePercentage(percent.Value));
        }

        return 0d;
    }

    private static ParagraphIndent ReadParagraphIndent(XElement? paragraphProperties, XElement? defaultParagraphProperties)
    {
        const uint maxTextMarginEmu = 51206400;
        string? rightMargin = (paragraphProperties?.Attribute("marR") ?? defaultParagraphProperties?.Attribute("marR"))?.Value;
        double marginRight = uint.TryParse(rightMargin, NumberStyles.Integer, CultureInfo.InvariantCulture, out uint emu) &&
            emu <= maxTextMarginEmu ? OoxUnits.EmuToPoints(emu) : 0d;
        return new ParagraphIndent(
            ReadParagraphEmuAttribute(paragraphProperties, defaultParagraphProperties, "marL"),
            marginRight,
            ReadParagraphEmuAttribute(paragraphProperties, defaultParagraphProperties, "indent"));
    }

    private static double ReadParagraphEmuAttribute(XElement? paragraphProperties, XElement? defaultParagraphProperties, string attributeName)
    {
        return paragraphProperties?.Attribute(attributeName) is { } attribute
            ? OoxUnits.EmuToPoints(long.Parse(attribute.Value, CultureInfo.InvariantCulture))
            : defaultParagraphProperties?.Attribute(attributeName) is { } defaultAttribute
                ? OoxUnits.EmuToPoints(long.Parse(defaultAttribute.Value, CultureInfo.InvariantCulture))
                : 0d;
    }

    private static IReadOnlyList<PptxTabStop> ReadTabStops(XElement? paragraphProperties, XElement? defaultParagraphProperties)
    {
        XElement? tabList = paragraphProperties?.Element(DrawingNamespace + "tabLst") ??
            defaultParagraphProperties?.Element(DrawingNamespace + "tabLst");
        if (tabList is null)
        {
            return [];
        }

        bool rightToLeft = OoxBoolean.IsTrue((string?)(paragraphProperties?.Attribute("rtl") ??
            defaultParagraphProperties?.Attribute("rtl")));
        return tabList
            .Elements(DrawingNamespace + "tab")
            .Where(tab => tab.Attribute("pos") is not null)
            .Select(tab => new PptxTabStop(OoxUnits.EmuToPoints(
                    OoxXml.ParseRequiredLong(tab, "pos", "PPTX tab stop", allowPhysicalCoordinate: true)),
                OoxXml.TrimXmlToken((string?)tab.Attribute("algn")) switch
                {
                    "r" => PptxTabAlignment.Right,
                    "ctr" when !rightToLeft => PptxTabAlignment.Center,
                    _ => PptxTabAlignment.Left
                }))
            .OrderBy(tab => tab.Position)
            .ToArray();
    }

    private static double ReadDefaultTabSize(XElement? paragraphProperties, XElement? defaultParagraphProperties)
    {
        string? value = (string?)(paragraphProperties?.Attribute("defTabSz") ?? defaultParagraphProperties?.Attribute("defTabSz"));
        const int defaultTabStopEmus = 914400;
        long size = OoxUnits.ReadCoordinateEmus(value) is { } authored && authored is > 0 and <= int.MaxValue
            ? authored : defaultTabStopEmus;
        return OoxUnits.EmuToPoints(size);
    }

    private static PptxTabStop ResolveNextTab(double cursorX, double paragraphTextX, ResolvedParagraphTextStyle style)
    {
        double current = cursorX - paragraphTextX;
        foreach (PptxTabStop stop in style.TabStops)
        {
            if (stop.Position > current + PptxTextMetricRules.CoordinateTolerance)
            {
                return stop with { Position = paragraphTextX + stop.Position };
            }
        }

        double steps = Math.Ceiling((current + PptxTextMetricRules.CoordinateTolerance) / style.DefaultTabSize);
        return new PptxTabStop(paragraphTextX + steps * style.DefaultTabSize, PptxTabAlignment.Left);
    }

    private static LineSpacing ReadLineSpacing(XElement? paragraphProperties, XElement? defaultParagraphProperties)
    {
        XElement? spacing = paragraphProperties?.Element(DrawingNamespace + "lnSpc") ??
            defaultParagraphProperties?.Element(DrawingNamespace + "lnSpc");
        if (spacing?.Element(DrawingNamespace + "spcPts")?.Attribute("val") is { } points)
        {
            return LineSpacing.Absolute(Math.Max(PptxTextMetricRules.MinimumLineSpacing, int.Parse(points.Value, CultureInfo.InvariantCulture) / 100d));
        }

        if (spacing?.Element(DrawingNamespace + "spcPct")?.Attribute("val") is { } percent)
        {
            return LineSpacing.Multiple(Math.Max(PptxTextMetricRules.MinimumLineSpacing, OoxXml.ParsePercentage(percent.Value)), true, true);
        }

        return LineSpacing.Multiple(1d, false, true);
    }

    private static LineSpacing ApplyCompatibleLineSpacing(LineSpacing lineSpacing, bool compatibleLineSpacing, double defaultLineSpacingFactor)
    {
        return compatibleLineSpacing && !lineSpacing.IsExplicit
            ? LineSpacing.Multiple(defaultLineSpacingFactor, isExplicit: true, useNormalLineAdvance: false)
            : lineSpacing;
    }

    private static double ReadParagraphAdvance(LineSpacing lineSpacing, double fontSize)
    {
        return ReadLineAdvance(lineSpacing, fontSize);
    }

    private static double ReadLineAdvance(LineSpacing lineSpacing, double fontSize)
    {
        if (lineSpacing.IsAbsolute)
        {
            return lineSpacing.Resolve(fontSize);
        }

        double normalAdvance = fontSize * PptxTextMetricRules.CssNormalLineHeightFallback;
        return lineSpacing.IsExplicit
            ? (lineSpacing.UseNormalLineAdvance ? normalAdvance : fontSize) * lineSpacing.Value
            : normalAdvance;
    }

    private static double ReadFirstLineBaselineOffset(
        PptxTextParagraphModel paragraph,
        LineSpacing lineSpacing,
        TextAdvanceEstimator advanceEstimator,
        bool useOfficeBaselineFloor,
        bool useExplicitMultipleBaselineOffset)
    {
        bool startsWithManualLineBreak = paragraph.Runs.FirstOrDefault()?.Kind == PptxTextRunKind.Break;
        PptxTextRunModel? firstRun = paragraph.Runs.FirstOrDefault(run => run.Kind != PptxTextRunKind.Break);
        double fontSize = firstRun?.Style.NominalFontSize ?? paragraph.FirstLineFallbackFontSize;
        return startsWithManualLineBreak || paragraph.HasManualLineBreak
            ? ManualBreakBaselineOffset(fontSize, lineSpacing, useExplicitMultipleBaselineOffset)
            : LineBaselineOffset(fontSize, lineSpacing, firstRun?.Style, advanceEstimator, useOfficeBaselineFloor, useExplicitMultipleBaselineOffset);
    }

    private static double ReadManualBreakLineAdvance(LineSpacing lineSpacing, double fontSize)
    {
        return lineSpacing.IsExplicit ? ReadLineAdvance(lineSpacing, fontSize) : fontSize * PptxTextMetricRules.OfficeManualBreakDefaultLineHeightFallback;
    }

    private static double ReadFirstParagraphFontSize(XElement paragraph, XElement? defaultRunProperties)
    {
        const double defaultFontSize = 18d;
        foreach (var (child, _) in EnumerateParagraphLayoutRuns(paragraph))
        {
            if (child.Name == DrawingNamespace + "br")
            {
                return defaultFontSize;
            }

            XElement? runProperties = child.Element(DrawingNamespace + "rPr");
            if (runProperties?.Attribute("sz") is { } size)
            {
                return int.Parse(size.Value, CultureInfo.InvariantCulture) / 100d;
            }

            if (defaultRunProperties?.Attribute("sz") is { } defaultSize)
            {
                return int.Parse(defaultSize.Value, CultureInfo.InvariantCulture) / 100d;
            }

            return defaultFontSize;
        }

        return defaultFontSize;
    }

    private static bool UsesOfficeAutoNumberSequence(PptxParagraphBulletModel bullet, int level)
    {
        string type = bullet.AutoNumberType ?? "arabicPeriod";
        return bullet.Kind == PptxParagraphBulletKind.AutoNumber &&
            level is >= 0 and <= 8 && (bullet.AutoNumberStartAt ?? 1) is >= 1 and <= 32767 &&
            (bullet.AutoNumberStartAtValue is null || bullet.AutoNumberStartAt.HasValue) &&
            (ReadDecimalAutoNumberScheme(type) is not null || ReadLetterAutoNumberScheme(type) is not null);
    }

    private static (string Prefix, string Suffix)? ReadDecimalAutoNumberScheme(string type) => type switch
    {
        "arabicPlain" => ("", ""),
        "arabicPeriod" => ("", "."),
        "arabicParenBoth" => ("(", ")"),
        "arabicParenR" => ("", ")"),
        _ => null
    };

    private static (bool Roman, bool Upper, string Prefix, string Suffix)? ReadLetterAutoNumberScheme(string type) => type switch
    {
        "alphaLcPeriod" => (false, false, "", "."),
        "alphaUcPeriod" => (false, true, "", "."),
        "alphaLcParenR" => (false, false, "", ")"),
        "alphaUcParenR" => (false, true, "", ")"),
        "alphaLcParenBoth" => (false, false, "(", ")"),
        "alphaUcParenBoth" => (false, true, "(", ")"),
        "romanLcPeriod" => (true, false, "", "."),
        "romanUcPeriod" => (true, true, "", "."),
        "romanLcParenR" => (true, false, "", ")"),
        "romanUcParenR" => (true, true, "", ")"),
        "romanLcParenBoth" => (true, false, "(", ")"),
        "romanUcParenBoth" => (true, true, "(", ")"),
        _ => null
    };

    private static string? ReadBulletText(PptxParagraphBulletModel bullet, int level, ref int autoNumberValue,
        Dictionary<int, (string Type, int Start, int Next)> sequences, bool useSequence, bool advanceSequence)
    {
        if (bullet.Kind == PptxParagraphBulletKind.None || bullet.Kind == PptxParagraphBulletKind.Blip)
        {
            return null;
        }

        if (bullet.Kind == PptxParagraphBulletKind.Character)
        {
            return bullet.ResolvedCharacter;
        }

        if (bullet.Kind != PptxParagraphBulletKind.AutoNumber)
        {
            return null;
        }

        if (bullet.AutoNumberStartAt is { } start)
        {
            autoNumberValue = start;
        }

        int number = autoNumberValue;
        autoNumberValue++;
        int effectiveStart = bullet.AutoNumberStartAt ?? 1;
        string type = bullet.AutoNumberType ?? "arabicPeriod";
        if (useSequence)
        {
            foreach (int deeper in sequences.Keys.Where(key => key > level).ToArray())
            {
                sequences.Remove(deeper);
            }
            number = sequences.TryGetValue(level, out var previous) && previous.Type == type && previous.Start == effectiveStart
                ? previous.Next : effectiveStart;
            sequences[level] = (type, effectiveStart, number + (advanceSequence ? 1 : 0));
        }
        else
        {
            sequences.Clear();
        }
        if (ReadLetterAutoNumberScheme(type) is { } letter)
        {
            string text = letter.Roman ? FormatRomanNumber(number, letter.Upper) : FormatAlphaNumber(number, letter.Upper, useSequence);
            return letter.Prefix + text + letter.Suffix;
        }

        var (prefix, suffix) = ReadDecimalAutoNumberScheme(type) ?? ("", ".");
        return prefix + number.ToString(CultureInfo.InvariantCulture) + suffix;
    }

    private static bool IsSymbolBulletFont(XElement? bulletFont)
    {
        string? charset = (string?)bulletFont?.Attribute("charset");
        return charset is "2" or "-2";
    }

    private static string MapSymbolBulletText(string bullet)
    {
        Span<char> mapped = bullet.Length <= 256
            ? stackalloc char[bullet.Length]
            : new char[bullet.Length];
        for (int i = 0; i < bullet.Length; i++)
        {
            char ch = bullet[i];
            mapped[i] = ch <= 0x00FF
                ? (char)(0xF000 + ch)
                : ch;
        }

        return new string(mapped);
    }

    private static string FormatAlphaNumber(int value, bool upper, bool useOfficeSequence)
    {
        if (value <= 0)
        {
            return string.Empty;
        }

        if (!useOfficeSequence)
        {
            return OoxNumbering.ToAlphabetic(value, upper);
        }

        // Office uses a..z, aa..zz, aaa..zzz, cycling after thirty repeated letters.
        return OoxNumbering.ToRepeatedAlphabetic((value - 1) % (26 * 30) + 1, upper);
    }

    private static string FormatRomanNumber(int value, bool upper)
    {
        if (value <= 0)
        {
            return string.Empty;
        }

        string result = OoxNumbering.ToRomanUpper(value);
        return upper ? result : result.ToLowerInvariant();
    }

    private static BulletStyle ReadBulletStyle(PptxParagraphBulletModel bullet, double textFontSize, RgbColor textColor, string? textTypeface)
    {
        // Explicit buClr owns both components. Follow-text opacity retains its
        // current opaque behavior pending independent Office calibration.
        (RgbColor color, double alpha) = bullet.Paint ?? (textColor, 1d);
        double fontSize = textFontSize;
        if (bullet.SizeKind == PptxParagraphBulletSizeKind.Percent &&
            OoxXml.TryParsePercentage(bullet.SizeValue, out double sizePercent))
        {
            fontSize = textFontSize * Math.Max(0.1d, sizePercent);
        }
        else if (bullet.SizeKind == PptxParagraphBulletSizeKind.Points &&
            int.TryParse(bullet.SizeValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out int sizePoints))
        {
            fontSize = Math.Max(0.1d, sizePoints / 100d);
        }

        return new BulletStyle(fontSize, color, alpha, bullet.ResolvedFontTypeface ?? textTypeface);
    }

    private static (RgbColor Color, double Alpha)? ReadHighlightPaint(XElement? runProperties, XElement? defaultRunProperties,
        PptxTheme theme, PptxColorMap colorMap)
    {
        XElement? highlight = runProperties?.Element(DrawingNamespace + "highlight") ??
            defaultRunProperties?.Element(DrawingNamespace + "highlight");
        return PptxColorResolver.TryReadSolidColorWithAlpha(highlight, theme, colorMap, out RgbColor color, out double alpha)
            ? (color, alpha) : null;
    }

    private static TextVerticalAnchor ParseTextVerticalAnchor(string? anchor, bool useSlideImportFallback)
    {
        if (string.IsNullOrEmpty(anchor)) return TextVerticalAnchor.Top;
        string? token = OoxXml.TrimXmlToken(anchor);
        if (string.Equals(token, "t", StringComparison.OrdinalIgnoreCase)) return TextVerticalAnchor.Top;
        if (string.Equals(token, "ctr", StringComparison.OrdinalIgnoreCase)) return TextVerticalAnchor.Middle;
        if (string.Equals(token, "b", StringComparison.OrdinalIgnoreCase)) return TextVerticalAnchor.Bottom;
        // Office does not author these standard tokens. Its slide-shape import
        // lays out both with the same line positions as literal bottom anchoring.
        if (useSlideImportFallback && token is "just" or "dist") return TextVerticalAnchor.Bottom;
        return TextVerticalAnchor.Unknown;
    }

    private static async ValueTask<double> EstimateTextHeightAsync(
        IReadOnlyList<PptxTextParagraphModel> paragraphs,
        double textWidth,
        PptxTextBodyProperties bodyProperties,
        PresentationFontResolver? fontResolver = null,
        CancellationToken cancellationToken = default,
        bool measureNarrowCellChunks = false)
    {
        double height = 0d;
        fontResolver ??= new PresentationFontResolver(await WindowsFontResolver.CreateAsync(cancellationToken).ConfigureAwait(false), cancellationToken);
        var advanceEstimator = new TextAdvanceEstimator(fontResolver, cancellationToken);
        await PrepareParagraphFontsAsync(paragraphs, advanceEstimator, cancellationToken).ConfigureAwait(false);
        bool allowWrapping = TextBodyAllowsWrapping(bodyProperties);
        bool attachSpacesToFollowingWord = HasNoAutoFit(bodyProperties);
        bool useWindowsFontBoxForDefaultLineSpacing = !IsTableCellVerticalAnchorSource(bodyProperties.VerticalAnchorSource);
        bool hasEstimatedParagraph = false;
        double pendingSpacingAfter = 0d;
        foreach (PptxTextParagraphModel paragraph in paragraphs)
        {
            if (!paragraph.HasVisibleContent && !paragraph.HasLayoutContent) continue;

            ResolvedParagraphTextStyle paragraphStyle = paragraph.Style;
            LineSpacing lineSpacing = paragraphStyle.LineSpacing;
            double spacingBefore = paragraph.HasVisibleContent ? paragraphStyle.SpacingBefore : paragraph.EmptySpacingBefore;
            if (hasEstimatedParagraph || bodyProperties.UseParagraphSpacing)
            {
                height += pendingSpacingAfter + spacingBefore;
            }
            pendingSpacingAfter = paragraph.HasVisibleContent ? paragraphStyle.SpacingAfter : paragraph.EmptySpacingAfter;
            hasEstimatedParagraph = true;

            if (!paragraph.HasVisibleContent)
            {
                double emptyFontSize = paragraph.EndParagraphProperties is null
                    ? paragraphStyle.FontSize
                    : paragraph.EndParagraphStyle.FontSize;
                string? emptyTypeface = paragraph.EndParagraphStyle.Typeface;
                bool emptyBold = paragraph.EndParagraphStyle.Bold;
                bool emptyItalic = paragraph.EndParagraphStyle.Italic;
                height += ReadEstimatedAnchorEmptyLineAdvance(lineSpacing, emptyFontSize, emptyTypeface, emptyBold, emptyItalic, useWindowsFontBoxForDefaultLineSpacing, advanceEstimator);
                continue;
            }

            double paragraphFontSize = paragraphStyle.FontSize;

            PptxTextFlowParagraph flowParagraph = BuildTextFlowParagraph(paragraph, attachSpacesToFollowingWord, advanceEstimator);
            if (measureNarrowCellChunks && allowWrapping && paragraphStyle.Alignment == TextAlignment.Left &&
                paragraph.Bullet.Kind == PptxParagraphBulletKind.None && paragraphStyle.Indent == default &&
                flowParagraph.Runs is [var firstRun] && firstRun.Segments is [var firstSegment])
            {
                ResolvedRunTextStyle style = firstRun.Style;
                double fontSize = style.FontSize * firstSegment.FontScale;
                double advance = advanceEstimator.Measure(firstSegment.AdvanceText, fontSize, style.Typeface,
                    style.Bold, style.Italic, style.CharacterSpacing, style.KerningEnabled);
                if (IsOverwideDrawableTextSegment(firstSegment, advance, textWidth))
                {
                    int lines = SplitTextIntoFittingChunks(firstSegment.Text, textWidth + PptxTextMetricRules.WrapFitTolerance(fontSize),
                        fontSize, style, advanceEstimator).Length;
                    height += lines * ReadLineAdvance(lineSpacing, fontSize);
                    continue;
                }
            }

            double maxFontSize = 0d;
            string? lineTypeface = null;
            bool lineBold = false;
            bool lineItalic = false;
            double lineWidth = 0d;
            bool hasLineContent = false;
            foreach (PptxTextFlowRun flowRun in flowParagraph.Runs)
            {
                ResolvedRunTextStyle runStyle = flowRun.Style;
                foreach (PptxTextFlowSegment segment in flowRun.Segments)
                {
                    if (segment.Kind == PptxTextFlowSegmentKind.SoftHyphen)
                        continue;

                    if (segment.Kind == PptxTextFlowSegmentKind.Break)
                    {
                        // Flow already represents both a:br and literal line
                        // breaks. Both end an estimated line before anchoring.
                        height += ReadEstimatedAnchorLineAdvance(lineSpacing, ResolveLineFontSize(maxFontSize, paragraphFontSize), lineTypeface, lineBold, lineItalic, bodyProperties, advanceEstimator);
                        maxFontSize = 0d;
                        lineTypeface = null;
                        lineBold = false;
                        lineItalic = false;
                        lineWidth = 0d;
                        hasLineContent = false;
                        continue;
                    }

                    double fontSize = runStyle.FontSize * segment.FontScale;
                    double advance = advanceEstimator.Measure(
                        segment.AdvanceText,
                        fontSize,
                        runStyle.Typeface,
                        runStyle.Bold,
                        runStyle.Italic,
                        runStyle.CharacterSpacing,
                        runStyle.KerningEnabled);
                    if (allowWrapping &&
                        !string.IsNullOrWhiteSpace(segment.AdvanceText) &&
                        lineWidth > PptxTextMetricRules.TextStateTolerance &&
                        lineWidth + advance > textWidth)
                    {
                        height += ReadEstimatedAnchorLineAdvance(lineSpacing, ResolveLineFontSize(maxFontSize, paragraphFontSize), lineTypeface, lineBold, lineItalic, bodyProperties, advanceEstimator);
                        maxFontSize = fontSize;
                        lineTypeface = runStyle.Typeface;
                        lineBold = runStyle.Bold;
                        lineItalic = runStyle.Italic;
                        lineWidth = 0d;
                        hasLineContent = false;
                    }

                    if (string.IsNullOrWhiteSpace(segment.AdvanceText) && lineWidth <= PptxTextMetricRules.TextStateTolerance)
                    {
                        continue;
                    }

                    if (fontSize >= maxFontSize)
                    {
                        maxFontSize = fontSize;
                        lineTypeface = runStyle.Typeface;
                        lineBold = runStyle.Bold;
                        lineItalic = runStyle.Italic;
                    }

                    lineWidth += advance;
                    hasLineContent |= segment.Draw && segment.Text.Length > 0;
                }
            }

            if (hasLineContent || maxFontSize > PptxTextMetricRules.TextStateTolerance)
            {
                height += ReadEstimatedAnchorLineAdvance(lineSpacing, ResolveLineFontSize(maxFontSize, paragraphFontSize), lineTypeface, lineBold, lineItalic, bodyProperties, advanceEstimator);
            }
        }

        return height + (bodyProperties.UseParagraphSpacing ? pendingSpacingAfter : 0d);
    }

    private static bool IsTableCellVerticalAnchorSource(PptxTextBodyPropertySource source)
    {
        return source is PptxTextBodyPropertySource.TableCellProperties or PptxTextBodyPropertySource.TableCellStyle;
    }

    private static double ReadEstimatedAnchorLineAdvance(
        LineSpacing lineSpacing,
        double fontSize,
        string? typeface,
        bool bold,
        bool italic,
        PptxTextBodyProperties bodyProperties,
        TextAdvanceEstimator advanceEstimator)
    {
        if (lineSpacing.IsExplicit)
        {
            return ReadLineAdvance(lineSpacing, fontSize);
        }
        // Office centers absent-autofit content by line advances (North-clone plus ellipse probes 2026-09-06); explicit modes keep the font-box estimate below.
        if (HasAbsentAutofit(bodyProperties) && !IsTableCellVerticalAnchorSource(bodyProperties.VerticalAnchorSource))
        {
            return ReadLineAdvance(lineSpacing, fontSize);
        }

        OpenTypeFont? font = advanceEstimator.ResolveOpenTypeFont(typeface, bold, italic);
        if (font is null || font.UnitsPerEm == 0)
        {
            return ReadLineAdvance(lineSpacing, fontSize);
        }

        bool useWindowsFontBoxForDefaultLineSpacing = !IsTableCellVerticalAnchorSource(bodyProperties.VerticalAnchorSource);
        double metricUnits = useWindowsFontBoxForDefaultLineSpacing
            ? font.Os2.WindowsAscender + font.Os2.WindowsDescender
            : font.Os2.TypographicAscender - font.Os2.TypographicDescender + font.Os2.TypographicLineGap;
        double metricRatio = metricUnits / font.UnitsPerEm;
        if (metricRatio <= PptxTextMetricRules.MinimumFontLineBoxMetricRatio ||
            metricRatio > PptxTextMetricRules.MaximumFontLineBoxMetricRatio)
        {
            return ReadLineAdvance(lineSpacing, fontSize);
        }

        double metricAdvance = fontSize * metricRatio;
        double windowsAscenderRatio = font.Os2.WindowsAscender / (double)font.UnitsPerEm;
        if (useWindowsFontBoxForDefaultLineSpacing)
        {
            return Math.Max(ReadLineAdvance(lineSpacing, fontSize), metricAdvance);
        }

        if (!useWindowsFontBoxForDefaultLineSpacing &&
            windowsAscenderRatio > PptxTextMetricRules.MaximumOfficeBaselineWindowsAscenderRatio &&
            metricRatio <= PptxTextMetricRules.MaximumTableAnchorCompressedFontBoxRatio)
        {
            // Office does not let pathological compressed typographic boxes over-center table-cell text.
            return Math.Max(metricAdvance, ReadLineAdvance(lineSpacing, fontSize));
        }

        return metricAdvance;
    }

    private static double ReadEstimatedAnchorEmptyLineAdvance(
        LineSpacing lineSpacing,
        double fontSize,
        string? typeface,
        bool bold,
        bool italic,
        bool useWindowsFontBoxForDefaultLineSpacing,
        TextAdvanceEstimator advanceEstimator)
    {
        double paragraphAdvance = ReadLineAdvance(lineSpacing, fontSize);
        if (lineSpacing.IsExplicit || useWindowsFontBoxForDefaultLineSpacing)
        {
            return paragraphAdvance;
        }

        OpenTypeFont? font = advanceEstimator.ResolveOpenTypeFont(typeface, bold, italic);
        if (font is null || font.UnitsPerEm == 0)
        {
            return paragraphAdvance;
        }

        double metricUnits = font.Os2.WindowsAscender + font.Os2.WindowsDescender;
        double metricRatio = metricUnits / font.UnitsPerEm;
        if (metricRatio <= PptxTextMetricRules.MinimumFontLineBoxMetricRatio ||
            metricRatio > PptxTextMetricRules.MaximumFontLineBoxMetricRatio)
        {
            return paragraphAdvance;
        }

        double fontBoxAdvance = fontSize * metricRatio;
        return (paragraphAdvance + fontBoxAdvance) / 2d;
    }
}
