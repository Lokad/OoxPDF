using System.Diagnostics.CodeAnalysis;
using System.Text;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxLayoutEngine
{
    internal static string GetStaticStoryVariant(DocxPageSettings settings, DocxPageNumber pageNumber, int sectionFirstPageNumber = 1) =>
        IsStaticStoryVariantEnabled(settings, "first") && pageNumber.Physical == sectionFirstPageNumber ? "first" :
        IsStaticStoryVariantEnabled(settings, "even") &&
        pageNumber.Displayed % 2 == 0 ? "even" : "default";

    // Pre-layout ownership can exclude disabled variants without predicting a
    // section's page count. Placement applies first-page/parity selection below.
    internal static bool IsStaticStoryVariantEnabled(DocxPageSettings settings, string variant) =>
        string.Equals(variant, "default", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(variant, "first", StringComparison.OrdinalIgnoreCase) && settings.TitlePage == true ||
        string.Equals(variant, "even", StringComparison.OrdinalIgnoreCase) && settings.EvenAndOddHeaders == true;

    internal static bool IsStaticStoryVariantKnownDisabled(DocxPageSettings settings, string variant) =>
        (string.Equals(variant, "first", StringComparison.OrdinalIgnoreCase) ||
         string.Equals(variant, "even", StringComparison.OrdinalIgnoreCase)) &&
        !IsStaticStoryVariantEnabled(settings, variant);

    internal static (
        IReadOnlyList<DocxBodyElement> Header,
        IReadOnlyList<DocxBodyElement> Footer,
        IReadOnlyList<DocxFloatingDrawing> HeaderDrawings,
        IReadOnlyList<DocxFloatingDrawing> FooterDrawings)
        GetStaticFrameSources(DocxPageSettings settings, string variant) =>
        (settings.HeaderBodyElementsByType.GetValueOrDefault(variant, []),
         settings.FooterBodyElementsByType.GetValueOrDefault(variant, []),
         settings.HeaderFloatingDrawingsByType.GetValueOrDefault(variant, []),
         settings.FooterFloatingDrawingsByType.GetValueOrDefault(variant, []));

    private static DocxSelectedStaticStory SelectStaticHeaderFooter(DocxPageSettings settings, bool header, string variant)
    {
        // Office A/B (w52 title-page plus w53 even-pages probes, Word-COM rendered):
        // a selected-but-undefined first/even story renders empty on its pages; Word
        // does not fall back to the default story there.
        var bodiesByType = header ? settings.HeaderBodyElementsByType : settings.FooterBodyElementsByType;
        return bodiesByType.TryGetValue(variant, out IReadOnlyList<DocxBodyElement>? selected)
            ? new DocxSelectedStaticStory(selected, variant)
            : new DocxSelectedStaticStory([], null);
    }

    // Only the final pages decide whether every use of a deferred header tab was placed.
    internal static void ReportHeaderMarginTabWarnings(DocxDocument document, IReadOnlyList<DocxLayoutPage> pages,
        Action<OoxPdfDiagnostic>? sink, CancellationToken token)
    {
        if (sink is null || document.DeferredHeaderMarginTabs is not { Count: > 0 } expected) return;
        var placed = new HashSet<DocxHeaderMarginTab>(ReferenceEqualityComparer.Instance);
        var verified = new HashSet<DocxHeaderMarginTab>(ReferenceEqualityComparer.Instance);
        var failed = new HashSet<string>(StringComparer.Ordinal);
        for (int index = 0; index < pages.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            DocxLayoutPage page = pages[index];
            if (page.IsBlankParityPage) continue;
            string variant = GetStaticStoryVariant(page.PageSettings, page.GetPageNumber(index + 1), page.SectionFirstPageNumber);
            var paragraphs = SelectStaticHeaderFooter(page.PageSettings, header: true, variant).BodyElements
                .OfType<DocxParagraphElement>();
            placed.Clear();
            foreach (var line in page.StaticTextLines)
            {
                token.ThrowIfCancellationRequested();
                if (line.UsesHeaderMarginTab && line.SourceParagraph?.HeaderMarginTab is { } tab) placed.Add(tab);
            }

            foreach (var paragraph in paragraphs)
            {
                token.ThrowIfCancellationRequested();
                if (paragraph.Paragraph.HeaderMarginTab is not { } tab || !expected.ContainsKey(tab.PartName)) continue;
                if (placed.Contains(tab)) verified.Add(tab);
                else failed.Add(tab.PartName);
            }
        }

        var counts = verified.CountBy(tab => tab.PartName).ToDictionary();
        foreach (var (part, count) in expected)
        {
            token.ThrowIfCancellationRequested();
            if (failed.Contains(part) || counts.GetValueOrDefault(part) != count)
                sink(new OoxPdfDiagnostic("DOCX_POSITIONAL_TAB_APPROXIMATION", OoxPdfSeverity.Warning,
                    "DOCX feature 'absolute alignment tab' was detected and approximated.",
                    part, SlideIndex: null, PageIndex: null, Feature: "absolute alignment tab", Fallback: "Space"));
        }
    }

    private static bool SharesStaticStoryMeasurement(DocxLayoutPage page, DocxLayoutPage measured, int pageNumber, bool header)
    {
        if (measured.IsBlankParityPage || page.PageNumberOffset != measured.PageNumberOffset ||
            page.PageSettings.PageNumberFormat != measured.PageSettings.PageNumberFormat ||
            page.Width != measured.Width || page.Height != measured.Height ||
            page.MarginLeft != measured.MarginLeft || page.MarginRight != measured.MarginRight ||
            page.MarginTop != measured.MarginTop || page.MarginBottom != measured.MarginBottom ||
            (header
                ? page.HasFixedTopMargin != measured.HasFixedTopMargin || ResolveHeaderDistance(page) != ResolveHeaderDistance(measured)
                : page.HasFixedBottomMargin != measured.HasFixedBottomMargin || ResolveFooterDistance(page) != ResolveFooterDistance(measured)))
            return false;

        var number = page.GetPageNumber(pageNumber);
        string variant = GetStaticStoryVariant(page.PageSettings, number, page.SectionFirstPageNumber);
        string measuredVariant = GetStaticStoryVariant(measured.PageSettings, number, measured.SectionFirstPageNumber);
        var source = SelectStaticHeaderFooter(page.PageSettings, header, variant).BodyElements;
        var measuredSource = SelectStaticHeaderFooter(measured.PageSettings, header, measuredVariant).BodyElements;
        return ReferenceEquals(source, measuredSource) || source.Count == 0 && measuredSource.Count == 0;
    }

    private sealed record DocxSelectedStaticStory(IReadOnlyList<DocxBodyElement> BodyElements, string? VariantType);

    private static DocxSelectedStaticDrawings SelectStaticHeaderFooterDrawings(DocxPageSettings settings, bool header, string variant)
    {
        // Same no-fallback rule as text stories above (mechanism consistency; floating
        // drawings in undefined first/even stories are unprobed on their own).
        var drawingsByType = header ? settings.HeaderFloatingDrawingsByType : settings.FooterFloatingDrawingsByType;
        return drawingsByType.TryGetValue(variant, out IReadOnlyList<DocxFloatingDrawing>? selected)
            ? new DocxSelectedStaticDrawings(selected, variant)
            : new DocxSelectedStaticDrawings([], null);
    }

    private sealed record DocxSelectedStaticDrawings(IReadOnlyList<DocxFloatingDrawing> Drawings, string? VariantType);

    private static double ResolveHeaderDistance(DocxLayoutPage page)
    {
        return page.PageSettings.HeaderDistancePoints ?? DocxDefaults.HeaderFooterDistancePoints;
    }

    private static double ResolveFooterDistance(DocxLayoutPage page)
    {
        return page.PageSettings.FooterDistancePoints ?? DocxDefaults.HeaderFooterDistancePoints;
    }

    internal static IReadOnlyDictionary<int, DocxEffectiveSectionSettings> BuildEffectiveSectionSettings(DocxDocument document, out DocxEffectiveSectionSettings finalSectionSettings,
        CancellationToken cancellationToken = default)
    {
        var sectionSettingsByElementIndex = new Dictionary<int, DocxEffectiveSectionSettings>();
        IReadOnlyDictionary<string, IReadOnlyList<DocxBodyElement>> inheritedHeaderBodyElementsByType =
            new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase);
        IReadOnlyDictionary<string, IReadOnlyList<DocxBodyElement>> inheritedFooterBodyElementsByType =
            new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase);
        IReadOnlyDictionary<string, IReadOnlyList<DocxFloatingDrawing>> inheritedHeaderDrawingsByType =
            new Dictionary<string, IReadOnlyList<DocxFloatingDrawing>>(StringComparer.OrdinalIgnoreCase);
        IReadOnlyDictionary<string, IReadOnlyList<DocxFloatingDrawing>> inheritedFooterDrawingsByType =
            new Dictionary<string, IReadOnlyList<DocxFloatingDrawing>>(StringComparer.OrdinalIgnoreCase);

        for (int elementIndex = 0; elementIndex < document.BodyElements.Count; elementIndex++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (document.BodyElements[elementIndex] is not DocxSectionBreakElement sectionBreak)
            {
                continue;
            }

            DocxPageSettings effectiveSettings = ResolveEffectiveSectionSettings(
                sectionBreak.PageSettings,
                inheritedHeaderBodyElementsByType,
                inheritedFooterBodyElementsByType,
                inheritedHeaderDrawingsByType,
                inheritedFooterDrawingsByType);
            sectionSettingsByElementIndex[elementIndex] = new DocxEffectiveSectionSettings(
                effectiveSettings,
                CreateSectionLayoutProperties(sectionBreak));
            inheritedHeaderBodyElementsByType = effectiveSettings.HeaderBodyElementsByType;
            inheritedFooterBodyElementsByType = effectiveSettings.FooterBodyElementsByType;
            inheritedHeaderDrawingsByType = effectiveSettings.HeaderFloatingDrawingsByType;
            inheritedFooterDrawingsByType = effectiveSettings.FooterFloatingDrawingsByType;
        }

        finalSectionSettings = new DocxEffectiveSectionSettings(
            ResolveEffectiveSectionSettings(
                BuildFinalSectionSettings(),
                inheritedHeaderBodyElementsByType,
                inheritedFooterBodyElementsByType,
                inheritedHeaderDrawingsByType,
                inheritedFooterDrawingsByType),
            document.FinalSectionBreak is null
                ? new DocxSectionLayoutProperties(null, null, null, null, null, null, [])
                : CreateSectionLayoutProperties(document.FinalSectionBreak));
        return sectionSettingsByElementIndex;

        DocxPageSettings BuildFinalSectionSettings()
        {
            DocxPageSettings settings = document.PageSettings;
            return settings with
            {
                HeaderBodyElementsByType = ResolveFinalStaticBodies(settings.HeaderBodyElementsByType,
                    document.HeaderBodyElementsByType, document.HeaderParagraphs),
                FooterBodyElementsByType = ResolveFinalStaticBodies(settings.FooterBodyElementsByType,
                    document.FooterBodyElementsByType, document.FooterParagraphs)
            };
        }

        static IReadOnlyDictionary<string, IReadOnlyList<DocxBodyElement>> ResolveFinalStaticBodies(
            IReadOnlyDictionary<string, IReadOnlyList<DocxBodyElement>> section,
            IReadOnlyDictionary<string, IReadOnlyList<DocxBodyElement>> document,
            IReadOnlyList<DocxParagraph> defaultParagraphs)
        {
            // A block map owns its variants, including explicitly empty stories.
            if (section.Count != 0) return section;
            if (document.Count != 0) return document;
            if (defaultParagraphs.Count == 0) return section;
            return new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = defaultParagraphs.Select(DocxBodyElementFactory.CreateParagraph).ToArray()
            };
        }
    }

    private static DocxSectionLayoutProperties CreateSectionLayoutProperties(DocxSectionBreakElement sectionBreak)
    {
        return new DocxSectionLayoutProperties(
            sectionBreak.TypeValue?.ToValueString(),
            sectionBreak.ColumnCountValue,
            sectionBreak.ColumnEqualWidthValue,
            sectionBreak.ColumnSpaceValue,
            DocxSectionBreakElement.ParseColumnCount(sectionBreak.ColumnCountValue),
            ReadOptionalTwipsValue(sectionBreak.ColumnSpaceValue),
            sectionBreak.ColumnDefinitions
                .Select(column => new DocxSectionColumnLayoutProperties(
                    column.WidthValue,
                    column.SpaceValue,
                    ReadOptionalTwipsValue(column.WidthValue),
                    ReadOptionalTwipsValue(column.SpaceValue)))
                .ToArray());
    }

    private static DocxPageSettings ResolveEffectiveSectionSettings(
        DocxPageSettings settings,
        IReadOnlyDictionary<string, IReadOnlyList<DocxBodyElement>> inheritedHeaderBodyElementsByType,
        IReadOnlyDictionary<string, IReadOnlyList<DocxBodyElement>> inheritedFooterBodyElementsByType,
        IReadOnlyDictionary<string, IReadOnlyList<DocxFloatingDrawing>> inheritedHeaderDrawingsByType,
        IReadOnlyDictionary<string, IReadOnlyList<DocxFloatingDrawing>> inheritedFooterDrawingsByType)
    {
        return settings with
        {
            HeaderBodyElementsByType = MergeInheritedStaticItems(inheritedHeaderBodyElementsByType, settings.HeaderBodyElementsByType),
            FooterBodyElementsByType = MergeInheritedStaticItems(inheritedFooterBodyElementsByType, settings.FooterBodyElementsByType),
            HeaderFloatingDrawingsByType = MergeInheritedStaticItems(inheritedHeaderDrawingsByType, settings.HeaderFloatingDrawingsByType),
            FooterFloatingDrawingsByType = MergeInheritedStaticItems(inheritedFooterDrawingsByType, settings.FooterFloatingDrawingsByType)
        };
    }

    // The reader supplies a key even for an explicitly empty story. Replacing
    // that list clears the previous owner; an absent key inherits it unchanged.
    private static IReadOnlyDictionary<string, IReadOnlyList<T>> MergeInheritedStaticItems<T>(
        IReadOnlyDictionary<string, IReadOnlyList<T>> inheritedByType,
        IReadOnlyDictionary<string, IReadOnlyList<T>> localByType)
    {
        if (inheritedByType.Count == 0)
        {
            return localByType;
        }

        if (localByType.Count == 0)
        {
            return inheritedByType;
        }

        var merged = new Dictionary<string, IReadOnlyList<T>>(inheritedByType, StringComparer.OrdinalIgnoreCase);
        foreach ((string type, IReadOnlyList<T> items) in localByType)
        {
            merged[type] = items;
        }

        return merged;
    }

    private static DocxEffectiveSectionSettings? FindSectionSettingsAtOrAfter(
        IReadOnlyList<DocxBodyElement> elements,
        int startIndex,
        IReadOnlyDictionary<int, DocxEffectiveSectionSettings> sectionSettingsByElementIndex)
    {
        for (int i = Math.Max(0, startIndex); i < elements.Count; i++)
        {
            if (elements[i] is DocxSectionBreakElement && sectionSettingsByElementIndex.TryGetValue(i, out DocxEffectiveSectionSettings? settings))
            {
                return settings;
            }
        }

        return null;
    }

    private static DocxPageGeometry ResolveSectionGeometry(
        DocxDocument document,
        DocxEffectiveSectionSettings section,
        bool reserveMarkupMargin,
        bool retuneReserve,
        double printScale,
        int pageNumber)
    {
        DocxPageSettings effectiveSettings = section.PageSettings;
        double width = ReadOptionalTwipsValue(effectiveSettings.WidthValue) ?? document.PageWidthPoints;
        double height = ReadOptionalTwipsValue(effectiveSettings.HeightValue) ?? document.PageHeightPoints;
        (width, height) = DocxPageSettings.NormalizeDimensions(width, height, effectiveSettings.OrientationValue);

        var (marginLeft, marginRight, gutter) = ResolveAuthoredHorizontalMargins(document, effectiveSettings);
        double signedTop = ReadOptionalTwipsValue(effectiveSettings.MarginTopValue, allowNegativeMeasure: true)
            ?? document.MarginTopPoints;
        double marginTop = Math.Abs(signedTop);
        // Keep the authored right edge for the fixed review lane. Word mirrors
        // the body and inside gutter, while balloons remain at this odd-page edge.
        double oddAuthoredMarginRight = marginRight;
        bool evenMirroredPage = IsEvenMirroredPage(document, pageNumber);
        bool scaledMarkupReserve = reserveMarkupMargin && retuneReserve && Math.Abs(printScale - 1d) >= 0.000000001d;
        if (evenMirroredPage && (!reserveMarkupMargin || scaledMarkupReserve))
        {
            // Swap the authored margins before adding the inside gutter so
            // facing pages share the same body width.
            (marginLeft, marginRight) = (marginRight, marginLeft);
        }
        if (gutter > 0d)
        {
            if (document.Settings.GutterAtTop)
            {
                marginTop += gutter;
            }
            else if (document.Settings.MirrorMargins == true ? evenMirroredPage : effectiveSettings.GutterOnRight)
            {
                marginRight += gutter;
            }
            else
            {
                marginLeft += gutter;
            }
        }

        double authoredMarginLeft = marginLeft;
        double authoredMarginRight = marginRight;
        if (reserveMarkupMargin)
        {
            // The mirrored Word reference keeps the balloon lane on the right
            // on both pages. Only the inside gutter changes sides.
            marginRight = ResolveReservedMarkupRightMargin(width, marginLeft, marginRight, printScale, retuneReserve);
        }

        double markupMarginReservePoints = Math.Max(0d, Math.Max(marginLeft - authoredMarginLeft, marginRight - authoredMarginRight));
        if (evenMirroredPage && reserveMarkupMargin && !scaledMarkupReserve)
        {
            // The unscaled review profile sizes the right lane before mirroring
            // the opposite body edge.
            marginLeft = oddAuthoredMarginRight;
        }
        double signedBottom = ReadOptionalTwipsValue(effectiveSettings.MarginBottomValue, allowNegativeMeasure: true)
            ?? document.MarginBottomPoints;

        return new DocxPageGeometry(
            width,
            height,
            marginLeft,
            marginRight,
            markupMarginReservePoints,
            marginTop,
            Math.Abs(signedBottom),
            effectiveSettings,
            section.SectionProperties,
            CreateColumnFrames(
                width,
                section.SectionProperties))
        {
            // Negative OOXML values are fixed insets from the paper edge.
            HasFixedTopMargin = signedTop < 0d,
            HasFixedBottomMargin = signedBottom < 0d,
            MarkupLaneDesignBodyEnd = scaledMarkupReserve ? width - oddAuthoredMarginRight : null
        };

        IReadOnlyList<DocxLayoutColumnFrame> CreateColumnFrames(double pageWidth, DocxSectionLayoutProperties section)
        {
            double bodyWidth = Math.Max(1d, pageWidth - marginLeft - marginRight);
            int columnCount = Math.Max(1, section.EffectiveColumnCount ?? 1);
            bool usesExplicitWidths = OoxBoolean.IsOff(section.ColumnEqualWidthValue);
            if (columnCount == 1 && (!usesExplicitWidths || section.ColumnDefinitions.Count == 0))
            {
                return [new DocxLayoutColumnFrame(0, marginLeft, bodyWidth, null)];
            }

            if (usesExplicitWidths)
            {
                if (section.ColumnDefinitions.Count == 0)
                {
                    return [];
                }

                double x = marginLeft;
                var frames = new List<DocxLayoutColumnFrame>();
                for (int index = 0; index < section.ColumnDefinitions.Count; index++)
                {
                    DocxSectionColumnLayoutProperties column = section.ColumnDefinitions[index];
                    double customColumnWidth = Math.Max(1d, column.WidthPoints ?? 0d);
                    double? customGutter = index + 1 < section.ColumnDefinitions.Count
                        ? Math.Max(0d, column.SpacePoints ?? 0d)
                        : null;
                    frames.Add(new DocxLayoutColumnFrame(index, x, customColumnWidth, customGutter));
                    x += customColumnWidth + (customGutter ?? 0d);
                }

                return frames;
            }

            double columnGutter = Math.Max(0d, section.ColumnSpacePoints ?? 0d);
            double columnWidth = Math.Max(1d, (bodyWidth - columnGutter * (columnCount - 1)) / columnCount);
            return Enumerable.Range(0, columnCount)
                .Select(index => new DocxLayoutColumnFrame(
                    index,
                    marginLeft + index * (columnWidth + columnGutter),
                    columnWidth,
                    index + 1 < columnCount ? columnGutter : null))
                .ToArray();
        }
    }

    private static double ResolveReservedMarkupRightMargin(double pageWidth, double marginLeft, double marginRight, double printScale, bool retuneReserve)
    {
        double bodyWidth = Math.Max(1d, pageWidth - marginLeft - marginRight);
        if (bodyWidth <= MinimumMarkupBodyWidthPoints)
        {
            return marginRight;
        }

        double maxRightMargin = Math.Max(marginRight, pageWidth - marginLeft - MinimumMarkupBodyWidthPoints);
        double preferredMargin = PreferredMarkupMarginPoints;
        if (retuneReserve && Math.Abs(printScale - 1d) >= 0.000000001d)
        {
            // Uniform-scale break equivalence: scaled metrics break at the layout body, which
            // reads as layoutBody/scale in design space. Size the layout body to the authored
            // body times scale so breaks land where Word full-design layout breaks them.
            preferredMargin = Math.Max(marginRight, pageWidth - marginLeft - bodyWidth * printScale);
        }

        return Math.Max(marginRight, Math.Min(preferredMargin, maxRightMargin));
    }


    private static (double Left, double Right, double Gutter) ResolveAuthoredHorizontalMargins(
        DocxDocument document, DocxPageSettings settings) =>
        (ReadOptionalTwipsValue(settings.MarginLeftValue) ?? document.MarginLeftPoints,
            ReadOptionalTwipsValue(settings.MarginRightValue) ?? document.MarginRightPoints,
            Math.Max(0d, ReadOptionalTwipsValue(settings.GutterDistanceValue) ?? settings.GutterDistancePoints ?? 0d));

    private static bool HasSymmetricMarginsWithoutGutter(DocxDocument document, DocxPageSettings settings)
    {
        var (left, right, gutter) = ResolveAuthoredHorizontalMargins(document, settings);
        return left == right && gutter == 0d;
    }

    private static bool IsEvenMirroredPage(DocxDocument document, int pageNumber)
    {
        return document.Settings.MirrorMargins == true && pageNumber % 2 == 0;
    }

    private static DocxLayoutColumnFrame ResolveActiveColumnFrame(DocxPageGeometry page, int activeColumnIndex)
    {
        if (page.ColumnFrames.Count == 0)
        {
            return new DocxLayoutColumnFrame(0, page.MarginLeft, page.BodyWidth, null);
        }

        int index = Math.Clamp(activeColumnIndex, 0, page.ColumnFrames.Count - 1);
        return page.ColumnFrames[index];
    }

    private static double? ReadOptionalTwipsValue(string? value, bool allowNegativeMeasure = false)
    {
        return OoxUnits.ReadSectionTwipsMeasure(value, allowNegativeMeasure) is { } twips
            ? OoxUnits.TwipsToPoints(twips)
            : null;
    }

    private static bool ShouldInsertParityBlankPage(DocxSectionBreakType? boundary, int nextPageNumber) => boundary switch
    {
        DocxSectionBreakType.OddPage => nextPageNumber % 2 == 0,
        DocxSectionBreakType.EvenPage => nextPageNumber % 2 != 0,
        _ => false
    };
}
