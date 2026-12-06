using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxCachedPictureResultsKeepSourceAcrossPlacementsAndFormats()
    {
        foreach (string story in new[] { "body", "cell", "header", "footer" })
        foreach (bool vml in new[] { false, true })
        foreach (bool complex in new[] { false, true })
        foreach (var mode in Enum.GetValues<OoxPdfDocxMarkupMode>())
        {
            var before = PictureResultParagraph(ReadPictureResult(story, vml, complex, mode, baseline: true));
            var paragraph = PictureResultParagraph(ReadPictureResult(story, vml, complex, mode));
            var field = paragraph.FieldReferences.Single(f => f.Instruction!.Trim() == "REF StoredPicture");
            TestAssert.True(field.HasCachedResult && field.RendersCachedResult && !field.UsesPlaceholder,
                "A supported picture is a stored field result independently of ordinary text and image format.");
            TestAssert.Equal(0, field.ResultRunCount);
            TestAssert.Equal(before.Images.Count, paragraph.Images.Count);
            TestAssert.Equal(before.Equations.Count, paragraph.Equations.Count);
            TestAssert.True(before.Equations.Count > 0 && paragraph.InlineContent is not null, "Preserve the picture's supported equation neighbors.");
            TestAssert.Equal(DocxMathParagraphPolicy.GetPreparationEquations(before).Count,
                DocxMathParagraphPolicy.GetPreparationEquations(paragraph).Count);
        }
    }

    public static void DocxCachedPictureResultsPreservePaintAndNavigation()
    {
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (string story in new[] { "body", "cell", "header", "footer" })
        foreach (bool vml in new[] { false, true })
        foreach (bool complex in new[] { false, true })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            var beforeDiagnostics = new List<OoxPdfDiagnostic>(); var afterDiagnostics = new List<OoxPdfDiagnostic>();
            var before = renderer.RenderPagesAsync(ReadPictureResult(story, vml, complex, mode, baseline: true),
                beforeDiagnostics.Add, default).ToBlockingEnumerable().ToArray();
            var after = renderer.RenderPagesAsync(ReadPictureResult(story, vml, complex, mode),
                afterDiagnostics.Add, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(before.Length, after.Length);
            for (int index = 0; index < before.Length; index++)
            {
                TestAssert.Equal(before[index].Content, after[index].Content);
                TestAssert.Equal(before[index].Images.Count, after[index].Images.Count);
                TestAssert.Equal(before[index].Fonts.Count, after[index].Fonts.Count);
                TestAssert.True(before[index].Annotations.SequenceEqual(after[index].Annotations), "Field metadata cannot displace image, equation or navigation geometry.");
            }
            TestAssert.True(beforeDiagnostics.Select(d => d.Id).SequenceEqual(afterDiagnostics.Select(d => d.Id)),
                "The wrapper adds no unsupported-field or equation-omission warning.");
        }
    }

    public static void DocxInlineVmlRectanglesPreserveStoredPictures()
    {
        const string fixture = "CompositionProbes/cached-picture-result-vml-baseline";
        const string warning = "DOCX_UNSUPPORTED_VML";
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            var control = Render(asRectangle: false, null, out var baselineDiagnostics);
            var rectangle = Render(asRectangle: true, null, out var rectangleDiagnostics);
            TestAssert.Equal(1, control.Images.Count);
            TestAssert.True(rectangle.Images.Count == 1, "A rectangle owner must place the same internal image as the shape.");
            TestAssert.Equal(ReadPictureBounds(control).Single(), ReadPictureBounds(rectangle).Single());
            TestAssert.Equal(control.Content, rectangle.Content);
            TestAssert.True(baselineDiagnostics.SequenceEqual(rectangleDiagnostics), "The matching rectangle adds no fallback warning.");

            var metadata = Render(asRectangle: true, shape =>
            {
                var style = shape.Attribute("style")!;
                style.Value += ";position:relative";
                XNamespace o = "urn:schemas-microsoft-com:office:office";
                shape.Elements().Single().SetAttributeValue(o + "title", "Public image metadata");
            }, out var metadataDiagnostics);
            TestAssert.Equal(control.Content, metadata.Content);
            TestAssert.True(baselineDiagnostics.SequenceEqual(metadataDiagnostics), "Inline positioning and image title do not change ownership.");

            var outlined = Render(asRectangle: true, shape => shape.SetAttributeValue("strokecolor", "red"),
                out var outlinedDiagnostics);
            TestAssert.Equal(0, outlined.Images.Count);
            TestAssert.True(outlinedDiagnostics.Any(diagnostic => diagnostic.Id == warning), "An authored outline retains its VML fallback.");
            string text = DocxPageFootnoteNumberingTests.DecodeText(outlined);
            TestAssert.Contains("Following prose.", text);
            TestAssert.Contains("Review anchor.", text);

            PdfPage Render(bool asRectangle, Action<XElement>? edit, out List<OoxPdfDiagnostic> diagnostics)
            {
                var collected = new List<OoxPdfDiagnostic>();
                var source = ReadMutation(fixture, mode, false, false, (xml, _, _) =>
                {
                    if (!asRectangle) return;
                    XNamespace v = "urn:schemas-microsoft-com:vml";
                    var shape = xml.Descendants(v + "shape").Single();
                    shape.Name = v + "rect";
                    edit?.Invoke(shape);
                }, diagnosticSink: collected.Add);
                diagnostics = collected;
                return renderer.RenderPagesAsync(source, collected.Add, default).ToBlockingEnumerable().Single();
            }
        }
    }

    public static void DocxInlineVmlImageFilesPreserveStoredPictures()
    {
        const string fixture = "CompositionProbes/cached-picture-result-vml-baseline";
        const string warning = "DOCX_UNSUPPORTED_VML";
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        XNamespace v = "urn:schemas-microsoft-com:vml";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XNamespace o = "urn:schemas-microsoft-com:office:office";

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            var (control, baselineDiagnostics) = Render(null);
            var (image, imageDiagnostics) = Render(shape => shape.Name = v + "image");
            TestAssert.Equal(1, control.Images.Count);
            TestAssert.Equal(1, image.Images.Count);
            TestAssert.Equal(ReadPictureBounds(control).Single(), ReadPictureBounds(image).Single());
            TestAssert.Equal(control.Content, image.Content);
            TestAssert.True(baselineDiagnostics.SequenceEqual(imageDiagnostics),
                "A direct VML image file with the same stored raster uses the same paint and diagnostics as the shape.");

            var (croppedShape, croppedShapeDiagnostics) = Render(AddStoredCrop);
            var (croppedImage, croppedImageDiagnostics) = Render(shape =>
            {
                shape.Name = v + "image";
                shape.SetAttributeValue(o + "spid", "_x0000_s1025");
                shape.SetAttributeValue(o + "spt", "75");
                shape.SetAttributeValue(o + "title", "Public owner");
                AddStoredCrop(shape);
            });
            TestAssert.Equal(1, croppedImage.Images.Count);
            TestAssert.True(croppedShape.Content != control.Content, "The child crop must change how the raster image is sampled.");
            TestAssert.Equal(croppedShape.Content, croppedImage.Content);
            TestAssert.True(croppedShapeDiagnostics.SequenceEqual(croppedImageDiagnostics),
                "The crop and image titles belong to the same stored picture path.");

            foreach (Action<XElement> exclude in new Action<XElement>[]
            {
                owner => owner.SetAttributeValue("src", "https://example.invalid/replacement.png"),
                owner => owner.SetAttributeValue("gamma", "0.5"),
                owner => owner.SetAttributeValue("cropright", "32768f"),
                owner => owner.SetAttributeValue(o + "spt", "76"),
                owner => owner.SetAttributeValue("style", owner.Attribute("style")!.Value + ";rotation:15"),
                owner => owner.Elements().Single().SetAttributeValue(r + "id", "rStyles"),
                owner => owner.ReplaceWith(new XElement(v + "group", new XElement(owner))),
            })
            {
                var (fallback, diagnostics) = Render(shape =>
                {
                    shape.Name = v + "image";
                    exclude(shape);
                });
                TestAssert.Equal(0, fallback.Images.Count);
                TestAssert.Equal(1, diagnostics.Count(diagnostic => diagnostic.Id == warning));
                TestAssert.Contains("Following prose.", DocxPageFootnoteNumberingTests.DecodeText(fallback));
            }

            (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) Render(Action<XElement>? edit)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var source = ReadMutation(fixture, mode, false, false, (xml, _, _) =>
                    edit?.Invoke(xml.Descendants(v + "shape").Single()), diagnosticSink: diagnostics.Add);
                var page = renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single();
                return (page, diagnostics);
            }
        }

        void AddStoredCrop(XElement owner)
        {
            var data = owner.Elements().Single();
            data.SetAttributeValue("cropright", "16384f");
            data.SetAttributeValue(o + "title", "Public cropped raster");
        }
    }

    public static void DocxHiddenEndCellMarkKeepsFollowingProseOnTheSamePage()
    {
        const string following = "Following prose.";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode, CachedMathGeometry(mode));

        PdfPage[] ordinary = Render(168, null, out var ordinaryDiagnostics);
        PdfPage[] explicitOff = Render(168, false, out var offDiagnostics);
        PdfPage[] smallMark = Render(2, null, out var smallDiagnostics);
        PdfPage[] hiddenMark = Render(168, true, out var hiddenDiagnostics);

        TestAssert.Equal(2, ordinary.Length);
        TestAssert.True(explicitOff.Select(page => page.Content).SequenceEqual(ordinary.Select(page => page.Content)),
            "An explicit off value retains the large marker's row and page geometry.");
        TestAssert.True(!DocxPageFootnoteNumberingTests.DecodeText(ordinary[0]).Contains(following, StringComparison.Ordinal),
            "The ordinary 84-point marker moves the following prose to page two.");
        TestAssert.Contains(following, DocxPageFootnoteNumberingTests.DecodeText(ordinary[1]));
        TestAssert.Equal(1, smallMark.Length);
        TestAssert.True(hiddenMark.Length == 1, "A hidden end marker must leave the following prose on the first physical page.");
        TestAssert.Contains(following, DocxPageFootnoteNumberingTests.DecodeText(hiddenMark[0]));
        TestAssert.True(ReadPaint(smallMark[0]).SequenceEqual(ReadPaint(hiddenMark[0])),
            "The tiny ordinary marker can emit a space. The hidden marker preserves the visible glyphs and their positions.");

        var pictureBounds = ReadPictureBounds(ordinary[0]).Single().Bounds;
        var ordinaryMath = ReadPaint(ordinary[0], mathOnly: true);
        TestAssert.Equal("ratetimeratetime", string.Concat(ordinaryMath.Select(show => show.Text)).Normalize(NormalizationForm.FormKC));
        foreach (var page in new[] { explicitOff[0], smallMark[0], hiddenMark[0] })
        {
            TestAssert.Contains("/" + page.Images.Single().ResourceName + " Do", page.Content);
            TestAssert.Equal(pictureBounds, ReadPictureBounds(page).Single().Bounds);
            TestAssert.True(ReadPaint(page, mathOnly: true).SequenceEqual(ordinaryMath), "Both fractions keep their glyph positions on the first page.");
        }
        TestAssert.True(offDiagnostics.SequenceEqual(ordinaryDiagnostics) && smallDiagnostics.SequenceEqual(ordinaryDiagnostics) &&
            hiddenDiagnostics.SequenceEqual(ordinaryDiagnostics), "Changing only the marker does not change rendering diagnostics.");

        PdfPage[] Render(int markerSizeHalfPoints, bool? hideMark, out List<OoxPdfDiagnostic> diagnostics) =>
            RenderEndCellMarker(renderer, mode, markerSizeHalfPoints, hideMark, withBookmark: false, out diagnostics);
    }

    public static void DocxBookmarkedHiddenEndCellMarkKeepsFirstPageProseAndDestination()
    {
        const string following = "Following prose.";
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            PdfPage[] smallMark = RenderEndCellMarker(renderer, mode, 2, null, withBookmark: true, out var smallDiagnostics);
            PdfPage[] hiddenMark = RenderEndCellMarker(renderer, mode, 168, true, withBookmark: true, out var hiddenDiagnostics);
            PdfPage smallHiddenMark = RenderEndCellMarker(renderer, mode, 2, true, withBookmark: true, out _).Single();
            PdfPage plainHiddenMark = RenderEndCellMarker(renderer, mode, 168, true, withBookmark: false, out _).Single();
            TestAssert.Equal(1, smallMark.Length);
            TestAssert.True(hiddenMark.Length == 1, $"A hidden bookmark-only marker must keep the following prose on page one in {mode}.");
            var actual = hiddenMark[0];
            PdfPage[] spanned = RenderEndCellMarker(renderer, mode, 168, true, withBookmark: true,
                out var spanDiagnostics, (marker, w) =>
                {
                    var width = marker.Ancestors(w + "tbl").Single().Element(w + "tblGrid")!
                        .Elements(w + "gridCol").Last();
                    width.SetAttributeValue(w + "w", 720);
                    width.AddAfterSelf(new XElement(width));
                    marker.Parent!.Element(w + "tcPr")!.Element(w + "tcW")!
                        .AddAfterSelf(new XElement(w + "gridSpan", new XAttribute(w + "val", 2)));
                });
            TestAssert.Equal(1, spanned.Length);
            TestAssert.True(ReadPaint(actual).SequenceEqual(ReadPaint(spanned[0])) &&
                actual.Annotations.SequenceEqual(spanned[0].Annotations),
                $"Subdividing the cell's grid preserves visible content and navigation in {mode}.");
            TestAssert.Equal(ReadPictureBounds(actual).Single().Bounds, ReadPictureBounds(spanned[0]).Single().Bounds);
            TestAssert.True(spanDiagnostics.SequenceEqual(hiddenDiagnostics), "The equivalent grid has the same diagnostics.");
            TestAssert.Contains(following, DocxPageFootnoteNumberingTests.DecodeText(actual));
            TestAssert.True(ReadPaint(plainHiddenMark).SequenceEqual(ReadPaint(actual)),
                $"Both fractions and the following prose retain their visible positions in {mode}.");
            TestAssert.Equal("ratetimeratetime", string.Concat(ReadPaint(actual, mathOnly: true)
                .Select(show => show.Text)).Normalize(NormalizationForm.FormKC));
            TestAssert.Equal(ReadPictureBounds(plainHiddenMark).Single().Bounds, ReadPictureBounds(actual).Single().Bounds);
            TestAssert.True(hiddenDiagnostics.SequenceEqual(smallDiagnostics), "The bookmark does not add a rendering diagnostic.");

            var expectedLink = smallHiddenMark.Annotations.Single(link => link.Destination is not null);
            var actualLink = actual.Annotations.Single(link => link.Destination is not null);
            TestAssert.True(actualLink.Width > 0d && actualLink.Height > 0d, "The following prose keeps a visible-sized link hitbox.");
            TestAssert.Equal(expectedLink, actualLink);
            TestAssert.True(ReadPaint(smallHiddenMark).SequenceEqual(ReadPaint(actual)),
                "A hidden marker's size has no influence on visible positions.");
            var actualDestination = actualLink.Destination!.Value;
            TestAssert.Equal(0, actualDestination.PageIndex);
            var markedCell = DocxParagraphShadingTests.ReadRectangles(actual.Content).Single(rect => rect.Color == "F8CC83");
            TestAssert.True(actualDestination.Left is { } left && left >= markedCell.X - 3.001d && left <= markedCell.X + .001d &&
                actualDestination.Top is { } top && top >= markedCell.Y && top <= markedCell.Y + markedCell.Height,
                $"The link targets the marked second cell's placed entry in {mode}.");
        }

        const OoxPdfDocxMarkupMode final = OoxPdfDocxMarkupMode.Final;
        var finalRenderer = new DocxRenderer(resolver, final, CachedMathGeometry(final));
        PdfPage[] ordinary = RenderEndCellMarker(finalRenderer, final, 168, null, withBookmark: true, out _);
        PdfPage[] explicitOff = RenderEndCellMarker(finalRenderer, final, 168, false, withBookmark: true, out _);
        TestAssert.Equal(2, ordinary.Length);
        TestAssert.Contains(following, DocxPageFootnoteNumberingTests.DecodeText(ordinary[1]));
        TestAssert.Equal(0, ordinary[1].Annotations.Single(link => link.Destination is not null).Destination!.Value.PageIndex);
        TestAssert.True(ordinary.Select(page => page.Content).SequenceEqual(explicitOff.Select(page => page.Content)) &&
            ordinary[1].Annotations.SequenceEqual(explicitOff[1].Annotations),
            "An explicit off value retains the ordinary marker's two-page navigation.");
    }

    public static void DocxHiddenTerminalCellMarkKeepsVisiblePrefixAndFollowingProse()
    {
        const string cellText = "Cell content.";
        const string following = "Following prose.";
        const OoxPdfDocxMarkupMode final = OoxPdfDocxMarkupMode.Final;
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        var renderer = new DocxRenderer(resolver, final, CachedMathGeometry(final));

        PdfPage[] ordinary = Render(renderer, final, 168, null);
        PdfPage[] explicitOff = Render(renderer, final, 168, false);
        PdfPage smallMark = Render(renderer, final, 2, null).Single();
        PdfPage[] hiddenMark = Render(renderer, final, 168, true);
        TestAssert.True(ordinary.Length > 1 &&
            !DocxPageFootnoteNumberingTests.DecodeText(ordinary[0]).Contains(following, StringComparison.Ordinal),
            "An ordinary large terminal marker can still move the prose off page one.");
        TestAssert.Contains(following, DocxPageFootnoteNumberingTests.DecodeText(ordinary[^1]));
        TestAssert.True(ordinary.Select(page => page.Content).SequenceEqual(explicitOff.Select(page => page.Content)),
            "Explicitly disabling the flag keeps the ordinary pagination and paint.");
        TestAssert.True(hiddenMark.Length == 1, "A hidden terminal marker must keep the following prose on page one.");
        TestAssert.Contains(following, DocxPageFootnoteNumberingTests.DecodeText(smallMark));

        PdfPage recovered = hiddenMark[0];
        AssertComposedPaint(recovered, smallMark);
        PdfPage matchingMark = Render(renderer, final, 24, true).Single();
        TestAssert.True(ReadPaint(recovered).SequenceEqual(ReadPaint(matchingMark)),
            "Matching the visible prefix's font size on the hidden mark cannot change any visible glyph origin.");

        PdfPage spaced = Render(renderer, final, 168, true, prefixAfter: 160, markerBefore: 280, markerAfter: 200).Single();
        PdfPage combinedSpacing = Render(renderer, final, 168, true, prefixAfter: 480).Single();
        TestAssert.True(ReadPaint(spaced).SequenceEqual(ReadPaint(combinedSpacing)),
            "The collapsed 14-point paragraph gap and 10-point tail equal the combined 24-point trailing spacing.");
        TestAssert.True(CellFillHeight(spaced) > CellFillHeight(recovered) + 1d,
            "Removing the hidden marker line preserves its independent paragraph spacing in the row height.");
        TestAssert.Equal(CellFillHeight(spaced), CellFillHeight(combinedSpacing));

        const OoxPdfDocxMarkupMode review = OoxPdfDocxMarkupMode.AllMarkup;
        var reviewRenderer = new DocxRenderer(resolver, review, CachedMathGeometry(review));
        PdfPage reviewLargeMark = Render(reviewRenderer, review, 168, true).Single();
        PdfPage reviewMatchingMark = Render(reviewRenderer, review, 24, true).Single();
        AssertComposedPaint(reviewLargeMark, reviewMatchingMark);
        TestAssert.True(ReadPaint(reviewLargeMark).SequenceEqual(ReadPaint(reviewMatchingMark)),
            "Review keeps all visible glyph origins independent of the hidden marker's size.");

        static double CellFillHeight(PdfPage page) =>
            DocxParagraphShadingTests.ReadRectangles(page.Content).Single(rect => rect.Color == "F8CC83").Height;

        void AssertComposedPaint(PdfPage page, PdfPage control)
        {
            string text = DocxPageFootnoteNumberingTests.DecodeText(page);
            TestAssert.Contains(cellText, text);
            TestAssert.Contains(following, text);
            var math = ReadPaint(page, mathOnly: true);
            TestAssert.Equal("ratetimeratetime", string.Concat(math.Select(show => show.Text)).Normalize(NormalizationForm.FormKC));
            TestAssert.True(math.SequenceEqual(ReadPaint(control, mathOnly: true)), "The sibling fractions retain their glyph positions.");
            TestAssert.Equal(ReadPictureBounds(control).Single().Bounds, ReadPictureBounds(page).Single().Bounds);
        }

        PdfPage[] Render(DocxRenderer renderer, OoxPdfDocxMarkupMode mode, int markerSizeHalfPoints, bool? hideMark,
            int prefixAfter = 0, int markerBefore = 0, int markerAfter = 0) =>
            RenderEndCellMarker(renderer, mode, markerSizeHalfPoints, hideMark, withBookmark: false, out _, (marker, w) =>
            {
                var spacing = marker.Element(w + "pPr")!.Element(w + "spacing")!;
                spacing.SetAttributeValue(w + "before", markerBefore);
                spacing.SetAttributeValue(w + "after", markerAfter);
                marker.AddBeforeSelf(CreateEndCellTextParagraph(w, cellText, prefixAfter));
            });
    }

    public static void DocxEmptyLockedFieldKeepsHiddenTerminalCellMarkOnFirstPage()
    {
        const string cellText = "Cell content.";
        const string following = "Following prose.";
        const string cachedText = "Saved.";
        XElement empty = ReadAuthoredEmptyPageField();
        XNamespace w = empty.Name.Namespace;
        var live = new XElement(empty);
        live.SetAttributeValue(w + "fldLock", null);
        var cached = new XElement(empty);
        cached.Add(new XElement(w + "r", new XElement(w + "t", cachedText)));
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            var authored = Render(null, out var authoredDiagnostics);
            var edited = Render(empty, out var editedDiagnostics);
            AssertMathContentControlPages(authored, edited);
            TestAssert.True(authoredDiagnostics.SequenceEqual(editedDiagnostics),
                "A locked empty field leaves the original rendering diagnostics in place.");
            var page = edited.Single();
            PortableRenderingTests.ReadPaintedSourceLabels(page, [cellText, following]);
            TestAssert.Contains("/" + page.Images.Single().ResourceName + " Do", page.Content);
            TestAssert.Equal(ReadPictureBounds(authored.Single()).Single().Bounds, ReadPictureBounds(page).Single().Bounds);
            TestAssert.Equal("ratetimeratetime", string.Concat(ReadPaint(page, mathOnly: true)
                .Select(show => show.Text)).Normalize(NormalizationForm.FormKC));

            TestAssert.True(Render(live, out _).Any(p => ReadPaint(p).Any(show => show.Text is "1" or "2" or "3")),
                "An unlocked field keeps its live page value.");
            TestAssert.Contains(cachedText, string.Concat(Render(cached, out _).Select(DocxPageFootnoteNumberingTests.DecodeText)));

            PdfPage[] Render(XElement? field, out List<OoxPdfDiagnostic> diagnostics) =>
                RenderEndCellMarker(renderer, mode, 168, true, withBookmark: false, out diagnostics, (marker, word) =>
                {
                    marker.AddBeforeSelf(CreateEndCellTextParagraph(word, cellText, after: 0));
                    if (field is not null) marker.Add(new XElement(field));
                });
        }
    }

    public static void DocxEmptyLockedFieldKeepsNestedTableTerminalMarkOnFirstPage()
    {
        const string cellText = "Cell content.";
        const string following = "Following prose.";
        const string cachedText = "Saved.";
        XElement empty = ReadAuthoredEmptyPageField();
        XNamespace w = empty.Name.Namespace;
        var cached = new XElement(empty);
        cached.Add(new XElement(w + "r", new XElement(w + "t", cachedText)));
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            var baseline = Render(null, out var baselineDiagnostics);
            var edited = Render(empty, out var editedDiagnostics);
            AssertMathContentControlPages(baseline, edited);
            TestAssert.True(baselineDiagnostics.SequenceEqual(editedDiagnostics),
                "The empty field preserves the existing diagnostics.");
            var page = edited.Single();
            PortableRenderingTests.ReadPaintedSourceLabels(page, [cellText, following]);
            TestAssert.Contains("/" + page.Images.Single().ResourceName + " Do", page.Content);
            TestAssert.True(ReadPaint(baseline.Single(), mathOnly: true).SequenceEqual(ReadPaint(page, mathOnly: true)),
                "Both fractions retain their first-page positions.");
            TestAssert.Contains(cachedText, string.Concat(Render(cached, out _).Select(DocxPageFootnoteNumberingTests.DecodeText)));

            PdfPage[] Render(XElement? field, out List<OoxPdfDiagnostic> diagnostics) =>
                RenderEndCellMarker(renderer, mode, 168, true, withBookmark: false, out diagnostics, (marker, word) =>
                {
                    marker.AddBeforeSelf(CreateEndCellNestedTable(word, cellText));
                    if (field is not null) marker.Add(new XElement(field));
                });
        }
    }

    public static void DocxClosedEmptyComplexFieldKeepsTerminalCellMarksOnFirstPage()
    {
        const string cellText = "Cell content.";
        const string following = "Following prose.";
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var paragraph = ReadAuthoredPageFieldDonor().Descendants(w + "p")
            .Single(p => p.Descendants(w + "t").Any(text => text.Value.Contains("Complex empty:", StringComparison.Ordinal)));
        var closed = paragraph.Elements(w + "r")
            .Where(run => run.Element(w + "fldChar") is not null || run.Element(w + "instrText") is not null).ToArray();
        TestAssert.Equal(4, closed.Length);
        TestAssert.Equal("1", (string?)closed[0].Element(w + "fldChar")!.Attribute(w + "fldLock"));
        TestAssert.Equal("separate", (string?)closed[2].Element(w + "fldChar")!.Attribute(w + "fldCharType"));
        var instructionOnly = new[] { closed[0], closed[1], closed[3] };
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (bool nested in new[] { false, true })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            var baseline = Render([], out var baselineDiagnostics);
            var edited = Render(closed, out var editedDiagnostics);
            AssertMathContentControlPages(baseline, edited);
            TestAssert.True(baselineDiagnostics.SequenceEqual(editedDiagnostics),
                "The empty locked result preserves the original diagnostics.");
            var page = edited.Single();
            PortableRenderingTests.ReadPaintedSourceLabels(page, [cellText, following]);
            TestAssert.Contains("/" + page.Images.Single().ResourceName + " Do", page.Content);
            TestAssert.True(ReadPaint(baseline.Single(), mathOnly: true).SequenceEqual(ReadPaint(page, mathOnly: true)),
                "Both fractions retain their first-page positions.");
            TestAssert.True(Render(instructionOnly, out _).Length > 1,
                "A closed instruction without a result separator retains its ordinary marker geometry.");

            PdfPage[] Render(XElement[] field, out List<OoxPdfDiagnostic> diagnostics) =>
                RenderEndCellMarker(renderer, mode, 168, true, withBookmark: false, out diagnostics, (marker, word) =>
                {
                    marker.AddBeforeSelf(nested ? CreateEndCellNestedTable(word, cellText)
                        : CreateEndCellTextParagraph(word, cellText, after: 0));
                    marker.Add(field.Select(run => new XElement(run)));
                });
        }
    }

    public static void DocxClearAutomaticShadingKeepsTerminalCellMarksOnFirstPage()
    {
        const string cellText = "Cell content.";
        const string following = "Following prose.";
        const string visibleFill = "FB4024";
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (bool nested in new[] { false, true })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            var baseline = Render(null, out var baselineDiagnostics);
            var automatic = Render("auto", out var automaticDiagnostics);
            AssertMathContentControlPages(baseline, automatic);
            TestAssert.True(baselineDiagnostics.SequenceEqual(automaticDiagnostics),
                "A clear automatic background retains the existing diagnostics.");
            var page = automatic.Single();
            PortableRenderingTests.ReadPaintedSourceLabels(page, [cellText, following]);
            TestAssert.Contains("/" + page.Images.Single().ResourceName + " Do", page.Content);
            TestAssert.True(ReadPaint(baseline.Single(), mathOnly: true).SequenceEqual(ReadPaint(page, mathOnly: true)),
                "Both fractions retain their first-page positions.");
            TestAssert.True(Render(visibleFill, out _).SelectMany(p => DocxParagraphShadingTests.ReadRectangles(p.Content))
                .Any(rect => rect.Color == visibleFill), "An explicit clear color still paints the terminal paragraph.");

            PdfPage[] Render(string? fill, out List<OoxPdfDiagnostic> diagnostics) =>
                RenderEndCellMarker(renderer, mode, 168, true, withBookmark: false, out diagnostics, (marker, word) =>
                {
                    marker.AddBeforeSelf(nested ? CreateEndCellNestedTable(word, cellText)
                        : CreateEndCellTextParagraph(word, cellText, after: 0));
                    if (fill is not null)
                        marker.Element(word + "pPr")!.AddFirst(new XElement(word + "shd",
                            new XAttribute(word + "val", "clear"), new XAttribute(word + "color", "auto"),
                            new XAttribute(word + "fill", fill)));
                });
        }
    }

    private static XElement CreateEndCellNestedTable(XNamespace word, string text)
    {
        var width = new XElement(word + "tblW", new XAttribute(word + "w", 1440),
            new XAttribute(word + "type", "dxa"));
        return new XElement(word + "tbl", new XElement(word + "tblPr", width),
            new XElement(word + "tblGrid", new XElement(word + "gridCol", new XAttribute(word + "w", 1440))),
            new XElement(word + "tr", new XElement(word + "tc",
                new XElement(word + "tcPr", new XElement(word + "tcW", width.Attributes())),
                CreateEndCellTextParagraph(word, text, after: 0))));
    }

    private static XElement ReadAuthoredEmptyPageField()
    {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var empty = ReadAuthoredPageFieldDonor().Descendants(w + "fldSimple")
            .Single(field => (string?)field.Attribute(w + "instr") == " PAGE " && !field.HasElements);
        TestAssert.Equal("1", (string?)empty.Attribute(w + "fldLock"));
        return empty;
    }

    private static XDocument ReadAuthoredPageFieldDonor()
    {
        using var donor = ZipFile.OpenRead(NestedMathCasePath("locked-page-field-edges.docx"));
        using var part = donor.GetEntry("word/document.xml")!.Open();
        return XDocument.Load(part);
    }

    public static void DocxBookmarkedHiddenTerminalCellMarkFollowsItsOwnCellContent()
    {
        const string cellText = "Cell content.";
        const string following = "Following prose.";
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            PdfPage recovered = Render(renderer, mode, 168).Single();
            PdfPage matchingMark = Render(renderer, mode, 24).Single();
            TestAssert.Contains(cellText, DocxPageFootnoteNumberingTests.DecodeText(recovered));
            TestAssert.Contains(following, DocxPageFootnoteNumberingTests.DecodeText(recovered));
            TestAssert.True(ReadPaint(recovered).SequenceEqual(ReadPaint(matchingMark)),
                $"In {mode}, changing the hidden marker size preserves all visible glyph origins.");
            AssertSiblingPaint(recovered, matchingMark);
            PdfLinkAnnotation link = ReadLink(recovered);
            TestAssert.Equal(ReadLink(matchingMark), link);
            AssertTarget(recovered, link.Destination!.Value, "content.", expectedPageIndex: 0);
        }

        const OoxPdfDocxMarkupMode final = OoxPdfDocxMarkupMode.Final;
        var finalRenderer = new DocxRenderer(resolver, final, CachedMathGeometry(final));
        PdfPage[] shortControl = Render(finalRenderer, final, 2, split: true, hideMark: null);
        PdfPage[] split = Render(finalRenderer, final, 168, split: true);
        AssertSplitOwners(shortControl, "1-point control");
        AssertSplitOwners(split, "Hidden terminal marker");
        AssertSiblingPaint(split[0], shortControl[0]);

        void AssertSplitOwners(PdfPage[] pages, string witness)
        {
            TestAssert.True(pages.Length == 3, $"{witness} preserves the three occupied pages.");
            var labels = pages.SelectMany(page => ReadPaint(page)).Select(show => show.Text.Trim()).ToArray();
            foreach (var (prefix, count) in new[] { ("LEFT", 18), ("RIGHT", 9) })
            {
                var expected = Enumerable.Range(1, count).Select(index => prefix + index.ToString("D2", CultureInfo.InvariantCulture));
                TestAssert.True(labels.Where(label => label.StartsWith(prefix, StringComparison.Ordinal)).SequenceEqual(expected),
                    $"{witness} preserves all {prefix} paragraphs exactly once and in source order.");
            }
            TestAssert.Contains("LEFT18", DocxPageFootnoteNumberingTests.DecodeText(pages[2]));
            TestAssert.Contains(following, DocxPageFootnoteNumberingTests.DecodeText(pages[2]));
            TestAssert.True(pages.Take(2).All(page => page.Annotations.All(link => link.Destination is null)),
                "Only the physical page containing the following prose owns the link hitbox.");
            AssertTarget(pages[1], ReadLink(pages[2]).Destination!.Value, "RIGHT09", expectedPageIndex: 1);
        }

        static PdfLinkAnnotation ReadLink(PdfPage page)
        {
            var link = page.Annotations.Single(annotation => annotation.Destination is not null);
            TestAssert.True(link.Width > 0d && link.Height > 0d, "The following prose owns a usable link hitbox.");
            return link;
        }

        static void AssertTarget(PdfPage page, PdfLinkDestination target, string precedingWord, int expectedPageIndex)
        {
            TestAssert.Equal(expectedPageIndex, target.PageIndex);
            var preceding = ReadPaint(page).Where(show => show.Text.TrimEnd().EndsWith(precedingWord, StringComparison.Ordinal)).ToArray();
            TestAssert.True(preceding.Length != 0, $"The destination page retains the visible predecessor {precedingWord}.");
            TestAssert.True(target.Left is { } left && target.Top is { } top && top <= preceding.Min(show => show.Y) &&
                DocxParagraphShadingTests.ReadRectangles(page.Content).Any(cell => cell.Color == "F8CC83" &&
                    left >= cell.X - 3.001d && left <= cell.X + cell.Width && top >= cell.Y && top <= cell.Y + cell.Height),
                $"The destination follows {precedingWord} within the marked cell on page {expectedPageIndex + 1}.");
        }

        static void AssertSiblingPaint(PdfPage page, PdfPage control)
        {
            var math = ReadPaint(page, mathOnly: true);
            TestAssert.Equal("ratetimeratetime", string.Concat(math.Select(show => show.Text)).Normalize(NormalizationForm.FormKC));
            TestAssert.True(math.SequenceEqual(ReadPaint(control, mathOnly: true)), "The sibling fractions retain their glyph positions.");
            TestAssert.Equal(ReadPictureBounds(control).Single().Bounds, ReadPictureBounds(page).Single().Bounds);
        }

        PdfPage[] Render(DocxRenderer renderer, OoxPdfDocxMarkupMode mode, int markerSizeHalfPoints, bool split = false,
            bool? hideMark = true) => RenderEndCellMarker(renderer, mode, markerSizeHalfPoints, hideMark, withBookmark: true, out _, (marker, w) =>
        {
            marker.AddBeforeSelf(CreateEndCellTextParagraph(w, cellText));
            if (!split) return;
            var leftCell = marker.Parent!.Parent!.Element(w + "tc")!;
            for (int index = 1; index <= 18; index++)
                leftCell.Add(CreateEndCellTextParagraph(w, "LEFT" + index.ToString("D2", CultureInfo.InvariantCulture)));
            for (int index = 1; index <= 9; index++)
                marker.AddBeforeSelf(CreateEndCellTextParagraph(w, "RIGHT" + index.ToString("D2", CultureInfo.InvariantCulture)));
        });
    }

    private static XElement CreateEndCellTextParagraph(XNamespace w, string text, int after = 0) => new(w + "p",
        new XElement(w + "pPr", new XElement(w + "spacing", new XAttribute(w + "before", 0), new XAttribute(w + "after", after))),
        new XElement(w + "r",
            new XElement(w + "rPr", new XElement(w + "rFonts", new XAttribute(w + "ascii", "Arial"), new XAttribute(w + "hAnsi", "Arial")),
                new XElement(w + "sz", new XAttribute(w + "val", 24))),
            new XElement(w + "t", text)));

    private static (string Text, double X, double Y)[] ReadPaint(PdfPage page, bool mathOnly = false)
    {
        var mathFonts = page.Fonts.Where(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal))
            .Select(font => font.Font).ToHashSet();
        return DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
            .Where(show => !string.IsNullOrWhiteSpace(show.Text) && (!mathOnly || mathFonts.Contains(show.Font)))
            .Select(show => (show.Text, show.X, show.Y)).ToArray();
    }

    private static PdfPage[] RenderEndCellMarker(DocxRenderer renderer, OoxPdfDocxMarkupMode mode, int markerSizeHalfPoints,
        bool? hideMark, bool withBookmark, out List<OoxPdfDiagnostic> diagnostics, Action<XElement, XNamespace>? editMark = null)
    {
        const string fixture = "CompositionProbes/cached-picture-result-vml-baseline";
        var collected = new List<OoxPdfDiagnostic>();
        var document = ReadMutation(fixture, mode, false, false, (xml, w, _) =>
        {
            var body = xml.Root!.Element(w + "body")!;
            var table = body.Element(w + "tbl")!;
            var grid = table.Element(w + "tblGrid")!;
            grid.Element(w + "gridCol")!.SetAttributeValue(w + "w", 7920);
            grid.Add(new XElement(w + "gridCol", new XAttribute(w + "w", 1440)));
            var row = table.Element(w + "tr")!;
            row.Element(w + "tc")!.Element(w + "tcPr")!.Element(w + "tcW")!.SetAttributeValue(w + "w", 7920);
            var cellProperties = new XElement(w + "tcPr",
                new XElement(w + "tcW", new XAttribute(w + "w", 1440), new XAttribute(w + "type", "dxa")),
                new XElement(w + "shd", new XAttribute(w + "val", "clear"), new XAttribute(w + "fill", "F8CC83")));
            if (hideMark == true) cellProperties.Add(new XElement(w + "hideMark"));
            if (hideMark == false) cellProperties.Add(new XElement(w + "hideMark", new XAttribute(w + "val", "off")));
            var marker = new XElement(w + "p", new XElement(w + "pPr",
                new XElement(w + "spacing", new XAttribute(w + "before", 0), new XAttribute(w + "after", 0)),
                new XElement(w + "rPr",
                    new XElement(w + "rFonts", new XAttribute(w + "ascii", "Arial"), new XAttribute(w + "hAnsi", "Arial")),
                    new XElement(w + "sz", new XAttribute(w + "val", markerSizeHalfPoints)))));
            row.Add(new XElement(w + "tc", cellProperties, marker));
            if (withBookmark)
            {
                const string bookmark = "EndOfMarkerOnlyCell";
                marker.Add(new XElement(w + "bookmarkStart", new XAttribute(w + "id", 89), new XAttribute(w + "name", bookmark)),
                    new XElement(w + "bookmarkEnd", new XAttribute(w + "id", 89)));
                var following = body.Element(w + "p")!.Element(w + "r")!;
                following.ReplaceWith(new XElement(w + "hyperlink", new XAttribute(w + "anchor", bookmark), new XElement(following)));
            }
            editMark?.Invoke(marker, w);
            var section = body.Element(w + "sectPr")!;
            section.Element(w + "pgSz")!.SetAttributeValue(w + "h", 3480);
            var margins = section.Element(w + "pgMar")!;
            margins.SetAttributeValue(w + "top", 720);
            margins.SetAttributeValue(w + "bottom", 720);
        }, diagnosticSink: collected.Add);
        diagnostics = collected;
        return renderer.RenderPagesAsync(document, collected.Add, default).ToBlockingEnumerable().ToArray();
    }

    public static void DocxCachedPictureResultsKeepNestedComputedAndEmptyOwners()
    {
        foreach (bool vml in new[] { false, true })
        foreach (bool complex in new[] { false, true })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var nested = ReadPictureResult("body", vml, complex, mode, nested: true);
            var paragraph = PictureResultParagraph(nested);
            foreach (string instruction in new[] { "REF StoredPicture", "NUMPAGES" })
                TestAssert.True(paragraph.FieldReferences.Where(f => f.Instruction!.Trim() == instruction)
                    .All(f => f.HasCachedResult && f.RendersCachedResult && !f.UsesPlaceholder), "Nested stored results retain their independent locks.");
            var pages = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode, CachedMathGeometry(mode))
                .RenderPagesAsync(nested, null, default).ToBlockingEnumerable().ToArray();
            var baseline = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode, CachedMathGeometry(mode))
                .RenderPagesAsync(ReadPictureResult("body", vml, complex, mode, baseline: true, nested: true), null, default)
                .ToBlockingEnumerable().ToArray();
            TestAssert.Equal(baseline.Length, pages.Length);
            for (int index = 0; index < pages.Length; index++)
                TestAssert.True(baseline[index].Annotations.SequenceEqual(pages[index].Annotations),
                    "Picture-only source links retain the independently scoped navigation fallback.");
            TestAssert.True(paragraph.Hyperlinks.Any(link => link.Anchor == "PublicCalculation"), "The source link remains inspectable.");
            var computed = PictureResultParagraph(ReadPictureResult("body", vml, complex, mode, computed: true));
            TestAssert.True(computed.FieldReferences.Any(f => f.Kind == DocxFieldKind.Page && f.UsesPlaceholder && !f.RendersCachedResult),
                "Computed counters retain replacement ownership.");
        }
        foreach (bool complex in new[] { false, true })
        {
            var empty = ReadMutation("CompositionProbes/math-picture-first-table-single-cell", OoxPdfDocxMarkupMode.Final, false, false,
                (xml, w, _) => xml.Descendants(w + "drawing").Single().Parent!.ReplaceWith(
                    CachedMathField(w, new XElement(w + "r", new XElement(w + "drawing")), complex, "REF StoredPicture")));
            var field = DocxBlockTraversal.EnumerateBodyParagraphs(empty.BodyElements).SelectMany(p => p.FieldReferences).Single();
            TestAssert.True(!field.HasCachedResult && !field.RendersCachedResult,
                "An empty drawing shell must not become a stored picture result.");
        }
    }

    public static void DocxNestedFieldResultsRetainPictureAndNeighboringEquationInk()
    {
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (bool complexOuter in new[] { false, true })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            var baselineDiagnostics = new List<OoxPdfDiagnostic>();
            var control = renderer.RenderPagesAsync(Read(null, false, false), baselineDiagnostics.Add, default)
                .ToBlockingEnumerable().Single();
            TestAssert.Equal(1, control.Images.Count);
            var mathFonts = control.Fonts.Where(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal))
                .Select(font => font.Font).ToHashSet();
            string math = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(control, true)
                .Where(show => mathFonts.Contains(show.Font)).Select(show => show.Text)).Normalize(NormalizationForm.FormKC);
            TestAssert.Equal("ratetimeratetime", math);
            TestAssert.Contains("1", DocxPageFootnoteNumberingTests.DecodeText(control));

            foreach ((string instruction, bool complex, bool locked) in new[]
            {
                ("REF StoredPicture", false, false),
                ("NUMPAGES", false, true),
                ("NUMPAGES", false, false),
                ("NUMPAGES", true, false)
            })
            {
                var document = Read(instruction, complex, locked);
                var paragraph = PictureResultParagraph(document);
                TestAssert.Equal(1, paragraph.Images.Count);
                TestAssert.Equal(DocxFieldKind.Page, paragraph.Runs.Single(run => run.FieldKind is not null).FieldKind);
                TestAssert.Equal(2, paragraph.Equations.Count);
                if (complexOuter && instruction == "NUMPAGES" && !locked)
                    TestAssert.True(paragraph.FieldReferences.Single(field => field.Kind == DocxFieldKind.NumPages)
                        .CounterReplacedByOuterField, "A suppressed counter remains inspectable without becoming a layout dependency.");

                var diagnostics = new List<OoxPdfDiagnostic>();
                var actual = renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
                TestAssert.Equal(control.Content, actual.Content);
                TestAssert.Equal(1, actual.Images.Count);
                TestAssert.True(control.Images[0].Image.HasIdenticalContent(actual.Images[0].Image),
                    "The nested cache retains the authored picture pixels.");
                TestAssert.True(control.Annotations.SequenceEqual(actual.Annotations),
                    "A nested cache does not change the paragraph's navigation.");
                TestAssert.True(baselineDiagnostics.Select(item => item.Id).SequenceEqual(diagnostics.Select(item => item.Id)),
                    "Nested field metadata preserves the picture, neighboring equations and diagnostics.");
            }

            DocxDocument Read(string? instruction, bool complex, bool locked) =>
                ReadMutation("CompositionProbes/math-picture-first-table-single-cell", mode, false, false, (xml, w, _) =>
                {
                    var pictureRun = xml.Descendants(w + "drawing").Single().Parent!;
                    XElement[] cache = instruction is null ? [new XElement(pictureRun)] :
                        CachedMathField(w, new XElement(pictureRun), complex, instruction, locked);
                    pictureRun.ReplaceWith(CachedMathField(w, cache, complexOuter, "PAGE", locked: false));
                });
        }
    }

    public static void DocxCachedPictureResultsUseExactPackedFieldBoundaries()
    {
        foreach (bool vml in new[] { false, true })
        foreach (bool computed in new[] { false, true })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var split = PictureResultParagraph(ReadPictureResult("body", vml, complex: true, mode, computed: computed));
            var packed = PictureResultParagraph(ReadPictureResult("body", vml, complex: true, mode, computed: computed,
                packPictureInCache: true));
            var following = PictureResultParagraph(ReadPictureResult("body", vml, complex: true, mode, computed: computed,
                packPictureInCache: false));
            var splitField = split.FieldReferences.Single();
            var packedField = packed.FieldReferences.Single();
            var followingField = following.FieldReferences.Single();
            TestAssert.True(splitField.HasCachedResult && packedField.HasCachedResult,
                "A picture between the separator and end belongs to the cache in either run form.");
            TestAssert.Equal(!computed, packedField.RendersCachedResult);
            TestAssert.True(!followingField.HasCachedResult && !followingField.RendersCachedResult,
                "A picture after the end stays outside the cache even at the same text offset.");
            TestAssert.Equal(computed, packedField.UsesPlaceholder);
            TestAssert.Equal(computed, followingField.UsesPlaceholder);
            TestAssert.Equal(split.Equations.Count, packed.Equations.Count);
            TestAssert.Equal(1, packed.InlineContent!.OfType<DocxInlinePicture>().Count());
            TestAssert.Equal(1, following.InlineContent!.OfType<DocxInlinePicture>().Count());
        }
    }

    public static void DocxComputedFieldPicturesFollowCachedRevisions()
    {
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (bool vml in new[] { false, true })
        foreach (bool complex in new[] { false, true })
        foreach (string revision in new[] { "ins", "del" })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupMode.Original })
        {
            var document = ReadPictureResult("body", vml, complex, mode, computed: true, pictureRevision: revision);
            var paragraph = DocxBlockTraversal.EnumerateBodyParagraphs(document.BodyElements)
                .Single(p => p.FieldReferences.Any(field => field.Kind == DocxFieldKind.Page));
            bool includePicture = mode == OoxPdfDocxMarkupMode.AllMarkup ||
                (revision == "ins" ? mode == OoxPdfDocxMarkupMode.Final : mode == OoxPdfDocxMarkupMode.Original);
            TestAssert.Equal(includePicture ? 1 : 0, paragraph.Images.Count);
            TestAssert.True(paragraph.FieldReferences.Single().UsesPlaceholder &&
                paragraph.Runs.Single(run => run.FieldKind == DocxFieldKind.Page).Revision is null,
                "The computed page number retains the field's own source, independent of its picture.");
            if (includePicture)
            {
                var picture = paragraph.Images.Single();
                TestAssert.Equal(revision == "ins" ? DocxRevisionKind.Insertion : DocxRevisionKind.Deletion,
                    picture.Revisions.Single().Kind);
                if (revision == "ins")
                    TestAssert.True(picture.SourceRunStyle is not null, "The inserted picture retains its Review paint owner.");
            }

            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = new DocxRenderer(resolver, mode, CachedMathGeometry(mode))
                .RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
            TestAssert.Equal(includePicture ? 1 : 0, page.Images.Count);
            foreach (var image in page.Images)
                TestAssert.Contains("/" + image.ResourceName + " Do", page.Content);
            var mathFonts = page.Fonts.Where(font => font.ResourceName.StartsWith("Eq", StringComparison.Ordinal))
                .Select(font => font.Font).ToHashSet();
            string math = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true)
                .Where(show => mathFonts.Contains(show.Font)).Select(show => show.Text)).Normalize(NormalizationForm.FormKC);
            TestAssert.Equal("x+2ya+b=cx+2ya+b=c", math);
            TestAssert.True(diagnostics.All(item => item.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "A revised picture must keep its neighboring equations eligible to paint.");
        }
    }

    public static void DocxCachedPictureResultsMatchIndependentWordContentAndOrigins()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent picture/math origins use installed Windows fonts.");
        string cases = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "CompositionProbes"));
        using var gold = JsonDocument.Parse(File.ReadAllText(Path.Combine(cases, "cached-picture-results-office.json")));
        foreach (var row in gold.RootElement.GetProperty("Rows").EnumerateArray())
        {
            string input = Path.Combine(cases, row.GetProperty("Input").GetString()!);
            TestAssert.Equal(row.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
            var mode = row.GetProperty("Mode").GetString() == "final-preserve" ? OoxPdfDocxMarkupMode.Final : OoxPdfDocxMarkupMode.AllMarkup;
            var page = new DocxRenderer(null, mode, CachedMathGeometry(mode)).RenderPagesAsync(DocxTests.ReadDocx(input, mode), null, default)
                .ToBlockingEnumerable().Single();
            TestAssert.Equal(1, page.Images.Count);
            var fonts = page.Fonts.Where(f => f.ResourceName.StartsWith("Eq", StringComparison.Ordinal)).Select(f => f.Font).ToHashSet();
            var math = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true).Where(show => fonts.Contains(show.Font)).ToArray();
            TestAssert.Equal("ratetimeratetime", string.Concat(math.Select(s => s.Text)).Normalize(NormalizationForm.FormKC));
            TestAssert.Equal(16, math.Length);
            int index = 0;
            foreach (var anchor in row.GetProperty("MathOrigins").EnumerateArray())
            {
                var actual = math[4 * index++];
                TestAssert.True(Math.Abs(actual.X - anchor.GetProperty("X").GetDouble()) < 1d &&
                    Math.Abs(actual.Y - anchor.GetProperty("Y").GetDouble()) < .2d,
                    "Stored pictures preserve the existing independent1pt X/.2pt Y fraction-origin gate: " + input + "/" + mode);
            }
        }
    }

    private static DocxDocument ReadPictureResult(string story, bool vml, bool complex, OoxPdfDocxMarkupMode mode,
        bool baseline = false, bool nested = false, bool computed = false, bool? packPictureInCache = null,
        string? pictureRevision = null) =>
        ReadMutation("CompositionProbes/math-composition-unnumbered" + (story == "body" ? "" : "-" + story), mode, true, true,
            (xml, w, _) =>
            {
                var drawing = xml.Descendants(w + "drawing").Single();
                var run = drawing.Parent!;
                if (vml)
                {
                    XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
                    XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
                    XNamespace v = "urn:schemas-microsoft-com:vml";
                    XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                    var extent = drawing.Descendants(wp + "extent").Single();
                    string Size(string axis) => ((double)extent.Attribute(axis)! / 12700d).ToString(CultureInfo.InvariantCulture) + "pt";
                    drawing.ReplaceWith(new XElement(w + "pict", new XElement(v + "shape", new XAttribute("id", "PublicStoredPicture"),
                        new XAttribute("style", "width:" + Size("cx") + ";height:" + Size("cy")),
                        new XElement(v + "imagedata", new XAttribute(r + "id", drawing.Descendants(a + "blip").Single().Attribute(r + "embed")!.Value)))));
                }
                if (baseline && !nested) return;
                XElement cachedPicture = new(run);
                if (pictureRevision is not null)
                    cachedPicture = new XElement(w + pictureRevision, new XAttribute(w + "id", "31"),
                        new XAttribute(w + "author", "Cached picture"), cachedPicture);
                var content = baseline ? [cachedPicture]
                    : CachedMathField(w, cachedPicture, complex, computed ? "PAGE" : "REF StoredPicture", locked: !computed);
                if (packPictureInCache is bool inside)
                {
                    var controls = content.Where(item => item.Name == w + "r").SelectMany(item => item.Elements()).ToArray();
                    var picture = run.Elements().Where(child => child.Name == w + "drawing" || child.Name == w + "pict");
                    content = [new XElement(w + "r", inside
                        ? controls[..^1].Concat(picture).Append(controls[^1])
                        : controls.Concat(picture))];
                }
                if (nested)
                {
                    var link = new XElement(w + "hyperlink", new XAttribute(w + "anchor", "PublicCalculation"), content);
                    content = baseline ? [link] : CachedMathField(w, link, !complex, "NUMPAGES");
                }
                run.ReplaceWith(content);
            }, partOverride: story is "header" or "footer" ? "word/" + story + "1.xml" : null);

    private static DocxParagraph PictureResultParagraph(DocxDocument document) =>
        DocxBlockTraversal.EnumerateBodyParagraphs(document.BodyElements).Concat(document.EquationParts.SelectMany(part =>
            DocxBlockTraversal.EnumerateBodyParagraphs(part.BodyElements))).First(p => p.Images.Count != 0);
}
